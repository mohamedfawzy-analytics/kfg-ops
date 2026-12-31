"""The workbook's own numbers, person by person and day by day.

The daily reconciliation has to hold the AM, TL and Agent tables against the
workbook, row by row, and the cards above them, which are the same figures for
one person. The import gate only ever checked the sums, so the per-person
figures had no second opinion. This module is that second opinion: it reads the
workbook with the same rules the importers use - the same columns, the same
exclusions, the same GCA filtering - and answers "what should this person's row
say" for any set of people and any range of days.

Nothing here talks to the database. Every figure comes from the workbook; the
caller supplies the people (logins) and the days.

Rules it follows, all of them his:
  * AHT comes from the AHT tab with the CDM address-update skillsets left out of
    both the numerator and the denominator.
  * GCA counts one order once at its highest subtotal, only Closed orders from
    Call Center (Default), and leaves out any order the brand's OB tab carries.
    A brand's GCA% is sales / orders / that day's target.
  * A person's GCA for a brand is the orders-weighted average of the brand's
    day percentages over the days they had orders - the same weighting the page
    draws its chips with.
  * Occupancy is talk / (talk + idle), utilization is (logged - not ready) /
    logged, adherence is 1 - out of adherence / scheduled, conformance is the
    scheduled-weighted average, absence is the count of days flagged absent.
  * One OB row is one operator case and the amount is the cost on those rows.
"""
import collections
import datetime
import os
import re
import sys

import openpyxl
import tabname

tabname.install()


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ahtsrc

AHT_PREFIX = {'PH': 'PH', 'WS': 'PH', 'BK': 'BK', 'KB': 'KB&FF', 'FF': 'KB&FF',
              'Sub': 'SW', 'TB': 'TB', 'SB': 'SB', 'APB': 'APB', 'Ihop': 'APB'}
BRAND_SHEETS = {'PH': 'Pizza Hut', 'BK': 'Burger King', 'SW': 'Subway',
                'TB': 'Taco Bell', 'KB&FF': 'Kababji & FleyFley ', 'APB': 'APB'}
OB_SHEETS = {'PH': 'PH OB', 'BK': 'BK OB', 'SW': 'Sub OB', 'TB': 'TB OB', 'KB&FF': 'KB OB'}
TARGET_CODES = {'BK': 'BK', 'PH': 'PH', 'KB & FF': 'KB&FF', 'TB': 'TB', 'SW': 'SW', 'APB': 'APB'}


def secs(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v)
    if ':' in s:
        p = [float(x) for x in s.split(':')]
        while len(p) < 3:
            p = [0] + p
        return p[0] * 3600 + p[1] * 60 + p[2]
    try:
        return float(s)
    except ValueError:
        return 0.0


def dayof(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if v is None:
        return None
    try:
        return datetime.datetime.fromisoformat(str(v)[:19]).date()
    except ValueError:
        return None


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return None


def login_of(v):
    if isinstance(v, (int, float)):
        return str(int(v))
    return str(v or '').strip()


class Book(object):
    """Everything the workbook says, keyed so a person's row can be rebuilt."""

    def __init__(self, xl, d1=None, d2=None):
        self.xl = xl
        wb = openpyxl.load_workbook(xl, data_only=True, read_only=True)
        self.sheetnames = list(wb.sheetnames)
        self.d1, self.d2 = d1, d2
        self.agent = collections.defaultdict(lambda: collections.defaultdict(float))
        self.brand_day = {}                       # (day, brand) -> {orders, sales, target, pct}
        self.agent_brand = collections.defaultdict(lambda: [0, 0.0])   # (day, login, brand) -> [orders, sales]
        self.aht_brand = collections.defaultdict(lambda: [0.0, 0.0])   # (day, brand) -> [talk, calls]
        self.days = set()
        self.logins = set()
        self.notes = []
        self.alias = self._aliases(wb)
        self._perf(wb)
        self._hold(wb)
        self._aht(wb)
        self._workforce(wb)
        self._ops(wb)
        self._gca(wb)

    def _aliases(self, wb):
        """The brand tabs and some older exports still carry employees' old
        short login ids, while the page and the agent list use the new Avaya
        login. His Master Sheet maps one to the other, so every figure is filed
        under the login the page knows."""
        out = {}
        if not tabname.has(wb, 'Master Sheet'):
            return out
        rows = wb['Master Sheet'].iter_rows(values_only=True)
        try:
            hdr = [re.sub(r'\s+', ' ', str(x)).strip() for x in next(rows)]
        except StopIteration:
            return out
        if 'Login ID' not in hdr or 'New Avaya Login' not in hdr:
            return out
        iL, iN = hdr.index('Login ID'), hdr.index('New Avaya Login')
        for r in rows:
            old = login_of(r[iL])
            new = login_of(r[iN])
            if old and new and old != new:
                out[old] = new
        return out

    def login(self, v):
        lg = login_of(v)
        return self.alias.get(lg, lg)

    # ---- the workbook's own tabs -------------------------------------------
    def _in(self, d):
        if d is None:
            return False
        if self.d1 is not None and d < self.d1:
            return False
        if self.d2 is not None and d > self.d2:
            return False
        return True

    def _perf(self, wb):
        if not tabname.has(wb, 'Perf'):
            self.notes.append('no Perf tab')
            return
        for r in wb['Perf'].iter_rows(min_row=2, values_only=True):
            d = dayof(r[1])
            login = self.login(r[3])
            if not self._in(d) or not login:
                continue
            a = self.agent[(d, login)]
            a['offered'] += float(r[12] or 0)
            a['answered'] += float(r[13] or 0)
            a['short_calls'] += float(r[14] or 0)
            a['talk_time'] += secs(r[5])
            a['logged_in'] += secs(r[4])
            a['dn_talk'] += secs(r[6])
            a['not_ready'] += secs(r[7])
            a['idle'] += secs(r[10])
            self.days.add(d)
            self.logins.add(login)

    def _hold(self, wb):
        if not tabname.has(wb, 'HOLD'):
            return
        for r in wb['HOLD'].iter_rows(min_row=2, values_only=True):
            d = dayof(r[1])
            login = self.login(r[3])
            if not self._in(d) or not login:
                continue
            self.agent[(d, login)]['hold_time'] += secs(r[11])
            self.agent[(d, login)]['active_time'] += secs(r[8])

    def _aht(self, wb):
        if not tabname.has(wb, 'AHT'):
            self.notes.append('no AHT tab')
            return
        try:
            am = ahtsrc.build(wb, self.d1, self.d2)
        except KeyError:
            self.notes.append('the AHT tab could not be read')
            return
        for (d, login), (talk, calls) in am.items():
            login = self.login(login)
            a = self.agent[(d, str(login))]
            a['aht_talk'] += float(talk)
            a['aht_calls'] += float(calls)
            self.days.add(d)
            self.logins.add(str(login))
        # the same tab again, grouped by brand, for the AHT by brand chart
        for r in wb['AHT'].iter_rows(min_row=2, values_only=True):
            d = dayof(r[1])
            if not self._in(d):
                continue
            skill = str(r[2])
            code = AHT_PREFIX.get(skill.split('_')[0])
            if skill in ahtsrc.EXCLUDE:
                # his AHT by brand panel carries CDM as a row of its own. The CDM
                # skillsets stay out of every brand above, and are counted here so
                # the panel has something to be compared against.
                code = 'CDM'
            if not code:
                continue
            b = self.aht_brand[(d, code)]
            b[0] += secs(r[8])
            b[1] += int(r[5] or 0)

    def _workforce(self, wb):
        if not tabname.has(wb, 'Addh'):
            self.notes.append('no Addh tab')
            return
        rows = list(wb['Addh'].iter_rows(values_only=True))
        if not rows:
            return
        hdr = [str(x).strip() for x in rows[0]]

        def col(name):
            return hdr.index(name) if name in hdr else None
        iD, iL = col('Date'), col('Login ID')
        iO, iS = col('Total Out of adherence'), col('Sch')
        iC, iB = col('Conformance%'), col('count ABS')
        if iD is None or iL is None:
            self.notes.append('the Addh tab has no Date / Login ID column')
            return
        for r in rows[1:]:
            d = dayof(r[iD])
            login = self.login(r[iL])
            if not self._in(d) or not login:
                continue
            a = self.agent[(d, login)]
            a['scheduled'] += num(r[iS]) or 0.0
            a['out_of_adherence'] += num(r[iO]) or 0.0
            a['conformance'] += (num(r[iC]) or 0.0) * (num(r[iS]) or 0.0)
            a['abs_flag'] += num(r[iB]) or 0.0
            self.days.add(d)
            self.logins.add(login)

    def _ops(self, wb):
        if not tabname.has(wb, 'OP_Mistak'):
            self.notes.append('no OP_Mistak tab')
            return
        for r in wb['OP_Mistak'].iter_rows(min_row=2, values_only=True):
            d = dayof(r[0])
            if not self._in(d) or r[1] is None:
                continue
            login = self.login(r[1])
            a = self.agent[(d, login)]
            a['op_cases'] += 1
            c = r[15]
            a['op_cost'] += float(c) if isinstance(c, (int, float)) else 0.0
            if str(r[17]).strip() in ('1', '1.0', 'True', 'true'):
                a['op_direct'] += 1
            self.days.add(d)
            self.logins.add(login)

    def _gca(self, wb):
        """His GCA: distinct order ids, max subtotal per order, Closed and Call
        Center (Default) only, the brand's OB orders removed.

        The brand tabs, the OB tabs and the order rule come from his Targets tab,
        read from this same workbook; a tab that says nothing leaves the pairs and
        the rule the dashboard has always used."""
        import rules as rulebook
        RULES = rulebook.from_workbook(wb)
        brand_sheets = rulebook.brand_tabs(RULES)
        ob_sheets = {code: tab for code, tab, _ in rulebook.ob_tabs(RULES)}
        status_ok = rulebook.order_status(RULES)
        src_ok = rulebook.source_name(RULES)
        missing = [s for s in list(brand_sheets.values()) + ['GCA Target'] if not tabname.has(wb, s)]
        if missing:
            self.notes.append('no %s tab' % ', '.join(missing))
            return
        target = {}
        rows = wb['GCA Target'].iter_rows(values_only=True)
        hdr = [str(x).strip() for x in next(rows)]
        for r in rows:
            d = dayof(r[0])
            if d is None:
                continue
            for i, h in enumerate(hdr[1:], start=1):
                code = TARGET_CODES.get(h.replace('GCA (', '').replace(')', '').strip())
                if code and num(r[i]) is not None:
                    target[(d, code)] = num(r[i])
        per_order = collections.defaultdict(dict)
        order_agent = {}
        for code, sheet in brand_sheets.items():
            if not tabname.has(wb, sheet):
                continue
            rs = wb[sheet].iter_rows(values_only=True)
            h = [str(x).strip().lower() for x in next(rs)]
            need = ['dob', 'ordr_subtotal', 'src_name', 'orderstatus', 'orders']
            if any(k not in h for k in need):
                self.notes.append('the %s tab is missing a column GCA needs' % sheet)
                continue
            ix = {k: h.index(k) for k in need}
            ix['agent'] = h.index('agent') if 'agent' in h else None
            for r in rs:
                d = dayof(r[ix['dob']])
                if not self._in(d):
                    continue
                if str(r[ix['orderstatus']]).strip().casefold() != status_ok or str(r[ix['src_name']]).strip() != src_ok:
                    continue
                oid = r[ix['orders']]
                k = (d, code)
                per_order[k][oid] = max(per_order[k].get(oid, 0.0), float(r[ix['ordr_subtotal']] or 0))
                login = self.login(r[ix['agent']]) if ix['agent'] is not None else ''
                if login and (d, code, oid) not in order_agent:
                    order_agent[(d, code, oid)] = login
        for (d, code), orders in per_order.items():
            ob = set()
            sheet = ob_sheets.get(code)
            if sheet and tabname.has(wb, sheet):
                rs = wb[sheet].iter_rows(values_only=True)
                h = [str(x).strip().lower() for x in next(rs)]
                if 'orders' in h:
                    j = h.index('orders')
                    ob = {r[j] for r in rs if r[j] is not None}
            kept = {o: v for o, v in orders.items() if o not in ob}
            t = target.get((d, code))
            orders_n = len(kept)
            sales = sum(kept.values())
            pct = (sales / orders_n / t * 100) if (orders_n and t) else None
            self.brand_day[(d, code)] = {'orders': orders_n, 'sales': sales, 'target': t, 'pct': pct}
            for o, v in kept.items():
                login = order_agent.get((d, code, o))
                if login:
                    b = self.agent_brand[(d, login, code)]
                    b[0] += 1
                    b[1] += v
        for (d, code), v in self.brand_day.items():
            self.days.add(d)

    # ---- what a person's row should say ------------------------------------
    def scope(self, logins, d1=None, d2=None):
        """The figures the page draws for a set of people over a range of days,
        built the way the page builds them."""
        want = set(self.alias.get(str(x), str(x)) for x in logins)
        d1 = d1 or self.d1
        d2 = d2 or self.d2
        s = collections.defaultdict(float)
        gca_w = collections.defaultdict(float)
        gca_s = collections.defaultdict(float)
        for (d, login), a in self.agent.items():
            if login not in want or (d1 and d < d1) or (d2 and d > d2):
                continue
            for k in ('offered', 'answered', 'short_calls', 'talk_time', 'logged_in', 'dn_talk',
                      'not_ready', 'idle', 'hold_time', 'active_time', 'aht_talk', 'aht_calls', 'scheduled',
                      'out_of_adherence', 'conformance', 'abs_flag', 'op_cases', 'op_cost'):
                s[k] += a.get(k, 0.0)
        for (d, login, code), (n, sales) in self.agent_brand.items():
            if login not in want or (d1 and d < d1) or (d2 and d > d2):
                continue
            if not n:
                continue
            gca_w[code] += n
            gca_s[code] += sales
        out = {
            'offered': s['offered'],
            'answered': s['answered'],
            'short_calls': s['short_calls'],
            'aht': (s['aht_talk'] / s['aht_calls']) if s['aht_calls'] else None,
            'absence': int(s['abs_flag']),
            'adherence': (100 * (1 - s['out_of_adherence'] / s['scheduled'])) if s['scheduled'] else None,
            'conformance': (100 * s['conformance'] / s['scheduled']) if s['scheduled'] else None,
            'occ': (100 * (s['talk_time'] + s['dn_talk']) / ((s['talk_time'] + s['dn_talk']) + s['idle']))
                   if ((s['talk_time'] + s['dn_talk']) + s['idle']) else None,
            'util': (100 * (s['logged_in'] - s['not_ready']) / s['logged_in']) if s['logged_in'] else None,
            'short_pct': (100 * s['short_calls'] / s['answered']) if s['answered'] else None,
            'hold_pct': (100 * s['hold_time'] / s['active_time']) if s['active_time'] else None,
            'op_cases': int(s['op_cases']),
            'op_cost': s['op_cost'],
            # his GCA for a person and a brand: their own AOV against the brand's
            # target - the same figure the brand chart is built from
            'gca': {k: (gca_s[k] / gca_w[k] / self.target_of(k) * 100)
                    for k in gca_w if gca_w[k] and self.target_of(k)},
        }
        return out

    def target_of(self, code):
        vals = [v['target'] for (d, c), v in self.brand_day.items() if c == code and v.get('target')]
        return (sum(vals) / len(vals)) if vals else None

    def day_scope(self, logins, day):
        return self.scope(logins, day, day)

    def brand_of_day(self, day):
        return {code: v for (d, code), v in self.brand_day.items() if d == day}
