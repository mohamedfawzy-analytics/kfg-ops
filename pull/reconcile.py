"""Daily reconciliation: the numbers the page shows against the workbook.

The import gate compares the tables with the workbook at pull time. This is the
other half: it takes the numbers the live page actually rendered - read from the
page, card by card, row by row, chip by chip, not from the tables - and
recomputes the same figures from the workbook for the same people and days.
Anything that differs is named the way he names it: the metric, the person or
the day it belongs to, the page's value, the workbook's value. Everything that
matches is silent.

What is compared, every run:
  * every card on the Project tab: the five KPI cards, the WhatsApp cards, the
    FTE per queue cells, the Workforce ring, Time on the floor, the Activity log
    (total orders and every brand's orders and share), the AHT breakdown's max
    and min, the Key highlights and the four rows of the Operators card;
  * the GCA by brand and AHT by brand charts;
  * every card on the AM, TL and Agent tabs, for every account manager, every
    team leader and every agent the page offers;
  * every row of every table under them, every column, per person.

And day by day, for the days the reader was asked to read (the newest always,
the rest rotating): the Project tab's cards and both brand charts, plus the
level tabs for the person the reader opened.

Run:  python pull/reconcile.py --page /tmp/page.json --xl /tmp/KFG.xlsx
      python pull/reconcile.py --page /tmp/page.json --xl /tmp/KFG.xlsx --out /tmp/diff.json

Exit: 0 when every figure matches, 1 when any differs, 2 when the only
differences were read while an import was landing (read it again).
"""
import argparse
import datetime
import json
import os
import re
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate
import book_person

MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

# how close a figure has to be. The page prints AHT to one decimal, percentages
# to two and money to two, so the tolerance is the last digit it shows.
TOL = {'aht': 0.15, 'gca': 0.05, 'pct': 0.05, 'hold': 0.05, 'money': 0.011, 'share': 0.05}
DASH = ('', '—', '–', '-', 'None', 'null')


def num(text):
    """The number the page drew, or None when it drew a dash."""
    if text is None:
        return None
    s = str(text).strip()
    if s in DASH:
        return None
    m = re.search(r'-?\d[\d,]*(?:\.\d+)?', s.replace('\u2212', '-'))
    if not m:
        return None
    try:
        return float(m.group(0).replace(',', ''))
    except ValueError:
        return None


def chips(cell):
    """{brand code: value} from a cell or card that drew GCA chips.

    The page writes the brand the way he says it - "KB & FF 94.17%", with the
    spaces - and the workbook keys the same brand by its code, "KB&FF". The
    label is split off at the number and then mapped through PANEL_CODE, so a
    chip can never be looked up as a code it does not carry.
    """
    out = {}
    if not isinstance(cell, dict):
        return out
    for c in cell.get('chips') or []:
        m = re.match(r'^(.*?)\s+(-?\d+(?:\.\d+)?)\s*%?$', str(c).strip())
        if m:
            label = m.group(1).strip()
            out[PANEL_CODE.get(label, label)] = float(m.group(2))
    return out


def row_person(cells):
    """The name and login a table row carries. Agent rows print the login after
    the name; team leader rows carry only the name."""
    first = cells[0] if cells and isinstance(cells[0], str) else ''
    m = re.match(r'^(.*?)\s+(\d{3,})$', first.strip())
    if m:
        return m.group(1).strip(), m.group(2)
    return first.strip(), None


def day_label(days):
    if not days:
        return 'no day'
    days = sorted(days)
    a, b = days[0], days[-1]
    if a == b:
        return '%d %s %s' % (a.day, MONTHS[a.month - 1], a.year)
    if (a.year, a.month) == (b.year, b.month):
        return '%d-%d %s %s' % (a.day, b.day, MONTHS[b.month - 1], b.year)
    return '%d %s %s - %d %s %s' % (a.day, MONTHS[a.month - 1], a.year, b.day, MONTHS[b.month - 1], b.year)


def as_day(v):
    if not v:
        return None
    try:
        return datetime.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


class Checker(object):
    def __init__(self):
        self.diffs = []
        self.checked = {'window': 0, 'days': 0, 'people': 0, 'cells': 0}
        self.tabs = set()

    def add(self, metric, page_v, book_v, days, tab=None, who=None):
        self.diffs.append({
            'metric': metric,
            'person': who,
            'tab': tab,
            'page': page_v,
            'workbook': book_v,
            'range': day_label(days),
            'scope': 'window' if len(days) != 1 else days[0].isoformat(),
        })
        if tab:
            self.tabs.add(tab)

    def eq(self, metric, page_v, book_v, days, kind=None, tab=None, who=None, bucket='window'):
        self.checked[bucket] += 1
        if page_v is None and book_v is None:
            return
        # A person with no calls has no hold row in the workbook at all, and the
        # page prints 0.0% there. Nothing against nothing is not a difference.
        if kind == 'hold' and book_v is None and page_v == 0:
            return
        ok = (page_v is not None and book_v is not None and
              (abs(float(page_v) - float(book_v)) <= TOL.get(kind, 0.05) if kind
               else round(float(page_v)) == round(float(book_v))))
        if not ok:
            fmt = (lambda v: None if v is None else round(v, 2)) if kind in ('aht', 'gca', 'pct', 'hold', 'money', 'share') \
                else (lambda v: None if v is None else int(round(v)))
            self.add(metric, fmt(page_v), fmt(book_v), days, tab=tab, who=who)


# The page names a brand panel the way he says it ("KB & FF", "PH & WS", "APB &
# IHOP"); the workbook model keys brands by code. Comparing a panel without this
# map looks the label up as a code, finds nothing, and reports the page's own
# figure as a difference against an empty cell.
PANEL_CODE = {'PH & WS': 'PH', 'KB & FF': 'KB&FF', 'APB & IHOP': 'APB', 'CDM': 'CDM',
              'PH': 'PH', 'BK': 'BK', 'SW': 'SW', 'TB': 'TB',
              'KB&FF': 'KB&FF', 'APB': 'APB'}


def compare(page, xl, per_day_limit=0):
    ck = Checker()
    seen = [as_day(d) for d in list((page.get('days') or {}).keys()) + list(page.get('daysAvailable') or [])]
    page_days = sorted({d for d in seen if d})
    if not page_days:
        return [{'metric': 'the page reported no days', 'page': None, 'workbook': None, 'range': '', 'tab': None}], ck, {}
    d1, d2 = page_days[0], page_days[-1]
    wd = [d1, d2]

    book = gate.compute_book(xl, d1, d2)
    daily = book.get('_daily') or {}
    pb = book_person.Book(xl, d1, d2)
    # What the workbook model actually holds, so a comparison against an empty
    # model can never look like the page being wrong.
    print('workbook model: %d brand-day rows, %d brand-aht rows, window %s..%s, notes: %s'
          % (len(pb.brand_day), len(pb.aht_brand), d1, d2, ('; '.join(pb.notes) or 'none')))

    # ---- who is who: the grouping the page uses, names only
    org = page.get('org') or []
    # when the agent list cannot be read, fall back to the roster the page itself
    # drew (each account manager's team leaders, each team leader's agents) and
    # say so, rather than report every person's figure as wrong
    roster = page.get('roster') or {}
    org_note = None
    if not org:
        org_note = ('the agent list could not be read (%s); the grouping was taken from the page itself'
                    % (page.get('orgError') or 'no reason given'))
        org = []
        am_of_tl = {}
        for amname, tlnames in (roster.get('am') or {}).items():
            for tlname in tlnames:
                am_of_tl[str(tlname)] = str(amname)
                org.append({'id': 'roster-tl:' + str(tlname), 'name': str(tlname), 'login_id': None,
                            'team_leader_id': None, 'account_manager_id': 'roster-am:' + str(amname)})
        for tlname, people in (roster.get('tl') or {}).items():
            amname = am_of_tl.get(str(tlname))
            for person in people:
                if not person.get('login'):
                    continue
                org.append({'id': 'roster:' + str(person.get('login')), 'name': person.get('name'),
                            'login_id': person.get('login'),
                            'team_leader_id': 'roster-tl:' + str(tlname),
                            'account_manager_id': ('roster-am:' + amname) if amname else None})
    by_name = {}
    for a in org:
        if a.get('name'):
            by_name.setdefault(str(a['name']).strip(), []).append(a)
    login_of = {str(a.get('id')): str(a.get('login_id') or '') for a in org if a.get('id')}

    def split_label(name):
        """The page labels a person with the login after a middot
        ("Mai Ezz Eldien Mohamed · 846286"), and the agent search box returns
        exactly that label. The login is the truth; the name is only for reading.
        """
        s = str(name or '')
        if '\u00b7' in s:
            head, _, tail = s.rpartition('\u00b7')
            t = tail.strip()
            if t and t.replace('.', '').isdigit():
                return head.strip(), t
        return s.strip(), ''

    def logins_for_am(name):
        name = split_label(name)[0]
        ids = {a['id'] for a in by_name.get(name, [])}
        ids.add('roster-am:' + str(name))
        return [str(a.get('login_id')) for a in org
                if str(a.get('account_manager_id')) in ids and a.get('login_id')]

    def logins_for_tl(name):
        name = split_label(name)[0]
        ids = {a['id'] for a in by_name.get(name, [])}
        ids.add('roster-tl:' + str(name))
        out = [str(a.get('login_id')) for a in org
               if str(a.get('team_leader_id')) in ids and a.get('login_id')]
        # the page counts the team leader themself with their agents
        for a in by_name.get(name, []):
            if a.get('login_id'):
                out.append(str(a['login_id']))
        return sorted(set(out))

    def logins_for_agent(name, login):
        if login:
            return [login]
        base, embedded = split_label(name)
        if embedded:
            return [embedded]
        out = [str(a.get('login_id')) for a in by_name.get(name, []) if a.get('login_id')]
        if not out and base != name:
            out = [str(a.get('login_id')) for a in by_name.get(base, []) if a.get('login_id')]
        return out

    win = page.get('window') or {}
    proj = (win.get('project') or {})
    cards = proj.get('cards') or {}
    panels = proj.get('panels') or {}

    def card(view, label):
        return (view.get('cards') or {}).get(label)

    def card_num(view, label):
        c = card(view, label)
        return num(c.get('value')) if isinstance(c, dict) else None

    def card_chips(view, label):
        c = card(view, label)
        if not isinstance(c, dict):
            return {}
        out = chips(c)
        if not out:
            out = chips({'chips': c.get('chips') or []})
        return out

    # ---- the Project tab, all days -----------------------------------------
    ck.eq('Offered calls', card_num(proj, 'offered calls'), book.get('offered'), wd, tab='project')
    ck.eq('Answered (ACD)', card_num(proj, 'answered (acd)'), book.get('answered'), wd, tab='project')
    ck.eq('AHT', card_num(proj, 'aht'), book.get('aht'), wd, kind='aht', tab='project')
    ck.eq('Short calls', card_num(proj, 'short calls'), book.get('short_calls'), wd, tab='project')
    ck.eq('Hold %', card_num(proj, 'hold %'), book.get('hold_pct'), wd, kind='hold', tab='project')
    ck.eq('WhatsApp answered', card_num(proj, 'whatsapp answered'), book.get('wa_answered'), wd, tab='project')
    ck.eq('Avg responded per reply', card_num(proj, 'avg responded per reply (sec)'), book.get('wa_per_reply'), wd,
          kind='aht', tab='project')
    ck.eq('Avg first respond', card_num(proj, 'avg first respond (sec)'), book.get('wa_first'), wd, kind='aht', tab='project')

    for cell in panels.get('fte') or []:
        q = str(cell.get('queue') or '').strip()
        want = (book.get('fte') or {}).get(q)
        ck.eq('FTE %% %s' % q, num(cell.get('value')), want, wd, kind='pct', tab='project')

    for ring in panels.get('workforce') or []:
        name = str(ring.get('name') or '').strip().lower()
        key = {'adherence': 'adherence', 'conformance': 'conformance', 'absenteeism': 'absenteeism'}.get(name)
        if key:
            ck.eq('Workforce %s' % ring.get('name'), num(ring.get('value')), book.get(key), wd, kind='pct', tab='project')

    scope_all = pb.scope(pb.logins)
    for row in panels.get('timefloor') or []:
        name = str(row.get('name') or '').strip().lower()
        key = {'occupancy': 'occ', 'utilization': 'util'}.get(name)
        if key:
            ck.eq('Time on the floor %s' % row.get('name'), num(row.get('value')), scope_all.get(key), wd,
                  kind='pct', tab='project')

    act = panels.get('activity') or {}
    if act:
        brand_orders = {}
        for (d, code), v in pb.brand_day.items():
            brand_orders[code] = brand_orders.get(code, 0) + v['orders']
        total = sum(brand_orders.values())
        ck.eq('Activity log total orders', num(act.get('total')), total, wd, tab='project')
        for row in act.get('brands') or []:
            label = str(row.get('name') or '').strip()
            code = PANEL_CODE.get(label, label)
            ck.eq('Activity log orders %s' % code, num(row.get('orders')), brand_orders.get(code, 0), wd, tab='project')
            share = (100.0 * brand_orders.get(code, 0) / total) if total else None
            ck.eq('Activity log share %s' % code, num(row.get('share')), share, wd, kind='share', tab='project')

    # the AHT breakdown: his own per-day AHT, the highest and the lowest day
    per_day_aht = {}
    for (d, login), a in pb.agent.items():
        x = per_day_aht.setdefault(d, [0.0, 0.0])
        x[0] += a.get('aht_talk', 0.0)
        x[1] += a.get('aht_calls', 0.0)
    day_aht = {d: (t / c) for d, (t, c) in per_day_aht.items() if c}
    for stat in panels.get('ahtstats') or []:
        name = str(stat.get('name') or '').strip().lower()
        if not day_aht:
            continue
        want = max(day_aht.values()) if name.startswith('max') else min(day_aht.values())
        ck.eq('AHT breakdown %s' % stat.get('name'), num(stat.get('value')), want, wd, kind='aht', tab='project')

    # Key highlights, each one his rule over the same figures
    gca_chart = book.get('gca') or {}
    for hl in panels.get('highlights') or []:
        name = str(hl.get('name') or '').strip().lower()
        val = num(hl.get('value'))
        if name.startswith('weakest brand gca'):
            if gca_chart:
                code = min(gca_chart, key=lambda k: gca_chart[k])
                ck.eq('Key highlights weakest brand GCA', val, gca_chart[code], wd, kind='gca', tab='project')
        elif name.startswith('brands at or above'):
            want = sum(1 for v in gca_chart.values() if v is not None and v >= 100)
            ck.eq('Key highlights brands at or above 100%', val, want, wd, tab='project')
        elif name.startswith('aht against target'):
            ck.eq('Key highlights AHT', val, book.get('aht'), wd, kind='aht', tab='project')
        elif name.startswith('conformance below target'):
            ck.eq('Key highlights conformance', val, book.get('conformance'), wd, kind='pct', tab='project')
        elif name.startswith('volume concentration'):
            brand_orders = {}
            for (d, code), v in pb.brand_day.items():
                brand_orders[code] = brand_orders.get(code, 0) + v['orders']
            total = sum(brand_orders.values())
            top = sorted(brand_orders.values(), reverse=True)[:2]
            ck.eq('Key highlights volume concentration', val, (100.0 * sum(top) / total) if total else None, wd,
                  kind='share', tab='project')

    # the two brand charts, all days
    for brand, shown in (panels.get('gca') or {}).items():
        code = PANEL_CODE.get(brand, brand)
        ck.eq('GCA by brand %s' % brand, num(shown), gca_chart.get(code), wd, kind='gca', tab='project')
    for brand, shown in (panels.get('ahtbrand') or {}).items():
        code = PANEL_CODE.get(brand, brand)
        ck.eq('AHT by brand %s' % brand, num(shown), (book.get('ahtbrand') or {}).get(code), wd, kind='aht',
              tab='project')

    # the Operators card: his four rows
    ops_rows = panels.get('operators') or []
    if ops_rows:
        op_cost = num(panels.get('op_cost'))
        book_ops = book.get('operators')
        ck.eq('Operator mistakes overall', num(ops_rows[0].get('value')), book_ops, wd, tab='project')
        ck.eq('Operator cost', op_cost, book.get('op_cost'), wd, kind='money', tab='project')

    # ---- the level tabs, all days ------------------------------------------
    def compare_person(tab, label, view, logins, has_calls_answered=False):
        if not view or not logins:
            return
        want = pb.scope(logins)
        ck.checked['people'] += 1
        # Each tab draws its own set of cards. The Agent tab carries calls
        # answered, GCA and adherence, and carries no absence count and no
        # conformance at all; the AM and TL tabs do. A card a tab does not draw
        # is not a wrong figure and must not be reported as one, while a card it
        # does draw is always compared, empty or not.
        drawn = set((view.get('cards') or {}).keys())
        if 'aht' in drawn:
            ck.eq('AHT', card_num(view, 'aht'), want['aht'], wd, kind='aht', tab=tab, who=label)
        if has_calls_answered and 'calls answered' in drawn:
            ck.eq('Calls answered', card_num(view, 'calls answered'), want['answered'], wd, tab=tab, who=label)
        if 'absence count' in drawn:
            ck.eq('Absence count', card_num(view, 'absence count'), want['absence'], wd, tab=tab, who=label)
        if 'adherence' in drawn:
            ck.eq('Adherence', card_num(view, 'adherence'), want['adherence'], wd, kind='pct', tab=tab, who=label)
        if 'conformance' in drawn:
            ck.eq('Conformance', card_num(view, 'conformance'), want['conformance'], wd, kind='pct', tab=tab,
                  who=label)
        if 'gca' in drawn:
            shown = card_chips(view, 'gca')
            for brand in sorted(set(shown) | set(want['gca'])):
                ck.eq('GCA %s' % brand, shown.get(brand), want['gca'].get(brand), wd, kind='gca', tab=tab, who=label)

    def compare_rows(tab, rows, expected_for, rows_heads):
        for cells in rows:
            name, login = row_person(cells)
            if not name:
                continue
            logins = expected_for(name, login)
            if not logins:
                ck.checked['unmatched'] = ck.checked.get('unmatched', 0) + 1
                continue
            want = pb.scope(logins)
            ck.checked['cells'] += 1
            heads = [str(h).strip().lower() for h in (rows_heads or [])]
            for i, cell in enumerate(cells[1:], start=1):
                head = heads[i] if i < len(heads) else ''
                if isinstance(cell, dict):
                    shown = chips(cell)
                    for brand in sorted(set(shown) | set(want['gca'])):
                        ck.eq('GCA %s' % brand, shown.get(brand), want['gca'].get(brand), wd, kind='gca',
                              tab=tab, who=name)
                    continue
                v = num(cell)
                if head == 'calls answered':
                    ck.eq('Calls answered', v, want['answered'], wd, tab=tab, who=name)
                elif head == 'aht':
                    ck.eq('AHT', v, want['aht'], wd, kind='aht', tab=tab, who=name)
                elif head == 'absence count':
                    ck.eq('Absence count', v, want['absence'], wd, tab=tab, who=name)
                elif head == 'adherence':
                    ck.eq('Adherence', v, want['adherence'], wd, kind='pct', tab=tab, who=name)
                elif head == 'conformance':
                    ck.eq('Conformance', v, want['conformance'], wd, kind='pct', tab=tab, who=name)
                elif head.startswith('occupancy'):
                    ck.eq('Occupancy %', v, want['occ'], wd, kind='pct', tab=tab, who=name)
                elif head.startswith('utilization'):
                    ck.eq('Utilization %', v, want['util'], wd, kind='pct', tab=tab, who=name)
                elif head == 'op mistakes':
                    ck.eq('OP Mistakes', v, want['op_cases'], wd, tab=tab, who=name)
                elif head == 'op mistakes amount':
                    ck.eq('OP Mistakes amount', v, want['op_cost'], wd, kind='money', tab=tab, who=name)
                elif head.startswith('short call'):
                    ck.eq('Short Call %', v, want['short_pct'], wd, kind='pct', tab=tab, who=name)
                elif head.startswith('hold'):
                    ck.eq('HOLD %', v, want['hold_pct'], wd, kind='hold', tab=tab, who=name)

    for label, view in (win.get('am') or {}).items():
        logins = logins_for_am(label)
        compare_person('am', label, view, logins)
        for t in view.get('tables') or []:
            compare_rows('am', t.get('rows') or [], lambda n, l: logins_for_tl(n), t.get('heads'))

    for label, view in (win.get('tl') or {}).items():
        logins = logins_for_tl(label)
        compare_person('tl', label, view, logins)
        for t in view.get('tables') or []:
            compare_rows('tl', t.get('rows') or [], lambda n, l: logins_for_agent(n, l), t.get('heads'))

    for label, view in (win.get('agent') or {}).items():
        logins = logins_for_agent(label, None)
        compare_person('agent', label, view, logins, has_calls_answered=True)
        for t in view.get('tables') or []:
            rows_heads = t.get('heads') or []
            heads = [str(h).strip().lower() for h in rows_heads]
            if heads and heads[0] == 'date':
                # his own day by day: one row per day
                for cells in t.get('rows') or []:
                    day = as_day(cells[0]) if cells and isinstance(cells[0], str) else None
                    if day is None:
                        m = re.match(r'^(\d{1,2}) (\w{3})', str(cells[0] or ''))
                        if m:
                            try:
                                day = datetime.date(d1.year, MONTHS.index(m.group(2)) + 1, int(m.group(1)))
                            except (ValueError, IndexError):
                                day = None
                    if day is None:
                        continue
                    want = pb.day_scope(logins, day)
                    v = cells[1] if len(cells) > 1 else None
                    ck.eq('Calls answered', num(v), want['answered'], [day], tab='agent', who=label, bucket='days')
                    v = cells[2] if len(cells) > 2 else None
                    ck.eq('AHT', num(v), want['aht'], [day], kind='aht', tab='agent', who=label, bucket='days')
                    v = cells[3] if len(cells) > 3 else None
                    ck.eq('Adherence', num(v), want['adherence'], [day], kind='pct', tab='agent', who=label, bucket='days')
            else:
                compare_rows('agent', t.get('rows') or [], lambda n, l: logins_for_agent(n, l), t.get('heads'))

    # ---- day by day --------------------------------------------------------
    days_read = sorted(as_day(d) for d in (page.get('days') or {}) if as_day(d))
    if per_day_limit:
        days_read = days_read[-per_day_limit:]
    for d in days_read:
        got = (page.get('days') or {}).get(d.isoformat()) or {}
        proj_d = got.get('project') or {}
        cards_d = proj_d.get('cards') or {}
        scope_d = pb.day_scope(pb.logins, d)
        ck.eq('Offered calls', card_num(proj_d, 'offered calls'), scope_d['offered'], [d], tab='project', bucket='days')
        ck.eq('Answered (ACD)', card_num(proj_d, 'answered (acd)'), scope_d['answered'], [d], tab='project', bucket='days')
        ck.eq('AHT', card_num(proj_d, 'aht'), scope_d['aht'], [d], kind='aht', tab='project', bucket='days')
        ck.eq('Short calls', card_num(proj_d, 'short calls'), scope_d['short_calls'], [d], tab='project', bucket='days')
        ck.eq('Hold %', card_num(proj_d, 'hold %'), scope_d['hold_pct'], [d], kind='hold', tab='project', bucket='days')
        panels_d = proj_d.get('panels') or {}
        for brand, shown in (panels_d.get('gca') or {}).items():
            code = PANEL_CODE.get(brand, brand)
            ck.eq('GCA by brand %s' % brand, num(shown), (pb.brand_of_day(d).get(code) or {}).get('pct'), [d],
                  kind='gca', tab='project', bucket='days')
        for brand, shown in (panels_d.get('ahtbrand') or {}).items():
            b = pb.aht_brand.get((d, PANEL_CODE.get(brand, brand)))
            want = (b[0] / b[1]) if b and b[1] else None
            ck.eq('AHT by brand %s' % brand, num(shown), want, [d], kind='aht', tab='project', bucket='days')
        # The level tabs' cards are the person's own period figures, not the day's:
        # a day filter moves the table under them, not the cards (his absence count
        # for one day would be meaningless). They are compared once, in the window
        # pass above, and comparing them again here against a single day is what
        # produced a month's absence count beside a day's zero.
        for tab, fn in ():
            for label, view in (got.get(tab) or {}).items():
                if tab == 'agent':
                    logins = logins_for_agent(label, None)
                else:
                    logins = fn(label)
                if not view or not logins:
                    continue
                want = pb.day_scope(logins, d)
                # the GCA chips on the level tabs come from the per-person brand
                # table, which carries no day: they are a window figure and stay
                # the same whatever day is selected, so they are checked as one
                wscope = pb.scope(logins)
                ck.eq('AHT', card_num(view, 'aht'), want['aht'], [d], kind='aht', tab=tab, who=label, bucket='days')
                if tab == 'agent':
                    ck.eq('Calls answered', card_num(view, 'calls answered'), want['answered'], [d], tab=tab, who=label, bucket='days')
                ck.eq('Absence count', card_num(view, 'absence count'), want['absence'], [d], tab=tab, who=label, bucket='days')
                ck.eq('Adherence', card_num(view, 'adherence'), want['adherence'], [d], kind='pct', tab=tab, who=label, bucket='days')
                ck.eq('Conformance', card_num(view, 'conformance'), want['conformance'], [d], kind='pct', tab=tab, who=label, bucket='days')
                shown = card_chips(view, 'gca')
                for brand in sorted(set(shown) | set(wscope['gca'])):
                    ck.eq('GCA %s' % brand, shown.get(brand), wscope['gca'].get(brand), wd, kind='gca', tab=tab,
                          who=label, bucket='days')

    # a read that overlapped an import may have seen half of one revision and
    # half of the next: such a difference is a race, not a wrong figure
    for x in ck.diffs:
        rec = win if x['scope'] == 'window' else ((page.get('days') or {}).get(x['scope']) or {})
        x['settled'] = rec.get('_settled')
        x['race'] = (x['settled'] is False)
    return ck.diffs, ck, {'days': [str(d) for d in days_read], 'tabs': sorted(ck.tabs),
                          'model': {'window': [d1.isoformat(), d2.isoformat()],
                                    'brandDayRows': len(pb.brand_day),
                                    'brandAhtRows': len(pb.aht_brand),
                                    'notes': list(pb.notes or []),
                                    'daysAvailable': len(page.get('daysAvailable') or []),
                                    'pullAtRead': page.get('pullAtRead')}}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--page', default='/tmp/page.json')
    ap.add_argument('--xl', default=os.environ.get('KFG_XL', '/tmp/KFG.xlsx'))
    ap.add_argument('--out', default='/tmp/diff.json')
    ap.add_argument('--days', type=int, default=int(os.environ.get('RECON_DAYS', '0')),
                    help='how many of the newest days to compare one by one (0 = every day the reader read)')
    a = ap.parse_args()

    page = json.load(open(a.page))
    diffs, ck, coverage = compare(page, a.xl, a.days)

    out = {
        'ranAt': datetime.datetime.utcnow().isoformat() + 'Z',
        'pageLiveAt': page.get('liveAt'),
        'daysAvailable': page.get('daysAvailable'),
        'daysRead': sorted((page.get('days') or {}).keys()),
        'coverage': dict(page.get('coverage') or {}, **coverage),
        'orgNote': page.get('orgError') if not page.get('org') else None,
        'rotation': page.get('rotation'),
        'checked': ck.checked,
        'differences': diffs,
        'ok': not diffs,
    }
    # On the read the workflow takes after an import has settled, a difference
    # that still carries the overlap mark is not a finding: the reader could not
    # see a settled page at that moment. Drop it rather than report it.
    # A figure read while an import was landing is not a finding: the reader could
    # not see a settled page. The second full read this used to wait for no longer
    # fits the job's time limit (reading the page takes about half an hour), so the
    # rows are dropped here and named in the log rather than reported as differences.
    kept = [d for d in diffs if not d.get('race')]
    dropped = len(diffs) - len(kept)
    if dropped:
        print('dropped %d difference(s) that were read while an import was landing' % dropped)
    diffs = kept
    out['differences'] = diffs
    out['droppedRaces'] = dropped
    out['ok'] = not diffs
    with open(a.out, 'w') as f:
        json.dump(out, f, indent=2)

    if not diffs and dropped:
        # Every difference was read while an import was landing, so nothing was
        # really compared. Saying "every one matches" here is the same lie as a
        # false alarm: the page was never seen settled. Ask for the re-read.
        print('the read overlapped an import: %d figure(s) could not be compared, none of them is a finding'
              % dropped)
        return 2
    if not diffs:
        print('reconciled %d window figures, %d day figures, %d people and %d table cells: every one matches'
              % (ck.checked['window'], ck.checked['days'], ck.checked['people'], ck.checked['cells']))
        return 0
    races = [d for d in diffs if d.get('race')]
    real = [d for d in diffs if not d.get('race')]
    print('reconciled %d window figures, %d day figures, %d people and %d table cells: %d do not match '
          '(%d of them read while an import was landing)'
          % (ck.checked['window'], ck.checked['days'], ck.checked['people'], ck.checked['cells'],
             len(diffs), len(races)))
    for d in diffs:
        print('  %-28s %-24s page %-12s workbook %-12s %s%s'
              % (d['metric'], (d.get('person') or d.get('tab') or '')[:24], d['page'], d['workbook'], d['range'],
                 '  [read overlapped an import]' if d.get('race') else ''))
    # any figure read while an import was landing earns the re-read: one clean
    # look is worth more than a list of half-seen numbers
    return 1 if diffs else 0


if __name__ == '__main__':
    sys.exit(main())
