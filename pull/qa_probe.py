"""Read-only probe: outbound-sales variants, and which scope of the Quality tab's
team rows reproduces his Power BI figures.

Nothing is written anywhere: the report goes to the private diagnostics sink.

    python pull/qa_probe.py > /tmp/probe.txt
    python monitor/private-diagnostic.py probe /tmp/probe.txt
"""
import collections
import datetime
import os

import openpyxl

XL = os.environ.get('KFG_XL', '/tmp/KFG.xlsx')
out = []


def say(*a):
    out.append(' '.join(str(x) for x in a))


def isdate(v):
    return isinstance(v, (datetime.datetime, datetime.date))


def dateof(v):
    return v.date() if isinstance(v, datetime.datetime) else v


def num(v):
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return 0.0


def oid(v):
    if v is None or isinstance(v, bool):
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = str(v).strip()
    return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s


wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)

# =============================== A. outbound sales ==============================
say('=== A. OUTBOUND SALES: every COMP_TYPEID in every OB tab ===')
TABS = [('PH', 'PH OB'), ('BK', 'BK OB'), ('KB', 'KB OB'), ('TB', 'TB OB'), ('SW', 'Sub OB')]
tabs = {}
for code, tab in TABS:
    if tab not in wb.sheetnames:
        say('%s missing' % tab)
        continue
    rows = list(wb[tab].iter_rows(values_only=True))
    hdr = [str(x).strip().lower() for x in rows[0]]
    i = {k: hdr.index(k) for k in ('comp_typeid', 'comp_amount', 'ordr_subtotal', 'orders', 'dob') if k in hdr}
    i['src'] = hdr.index('src_name') if 'src_name' in hdr else None
    i['st'] = hdr.index('orderstatus') if 'orderstatus' in hdr else None
    i['cx'] = hdr.index('canceled_orders') if 'canceled_orders' in hdr else None
    tabs[code] = (rows, i)
    say('')
    say('%s (%d rows)' % (tab, len(rows) - 1))
    agg = collections.defaultdict(lambda: [0, 0.0, collections.Counter()])
    for r in rows[1:]:
        k = str(r[i['comp_typeid']])
        a = agg[k]
        a[0] += 1
        a[1] += num(r[i['ordr_subtotal']])
        if i['st'] is not None:
            a[2][str(r[i['st']])] += 1
    for k in sorted(agg, key=lambda x: -agg[x][0]):
        n, amt, st = agg[k]
        say('  COMP_TYPEID %-5s rows %-5d ORDR_SUBTOTAL %10.3f  status %s' % (k, n, amt, dict(st)))

say('')
say('=== variants (amount = ORDR_SUBTOTAL unless named) ===')


def totals(src, force, amt, cnt, codes=None, cx=False):
    o = 0
    a = 0.0
    per = {}
    for code, (rows, i) in tabs.items():
        want = codes.get(code, 190) if codes else 190
        ids, n, ssum = set(), 0, 0.0
        for r in rows[1:]:
            try:
                if int(float(r[i['comp_typeid']])) != want:
                    continue
            except (TypeError, ValueError):
                continue
            if src and i['src'] is not None and str(r[i['src']] or '').strip() != 'Call Center (Default)':
                continue
            if force and i['st'] is not None and str(r[i['st']] or '').strip().lower() == 'force closed':
                continue
            if cx and i['cx'] is not None and num(r[i['cx']]) > 0:
                continue
            n += 1
            ssum += num(r[i[amt]])
            ids.add(oid(r[i['orders']]))
        per[code] = (len(ids), n, ssum)
        o += len(ids) if cnt == 'distinct' else n
        a += ssum
    return o, a, per


VAR = [
    ('190 only, any src, force in, distinct', 0, 0, 'ordr_subtotal', 'distinct', None, False),
    ('190 only, any src, force out, distinct', 0, 1, 'ordr_subtotal', 'distinct', None, False),
    ('190 only, CC only, force in, distinct', 1, 0, 'ordr_subtotal', 'distinct', None, False),
    ('190 only, CC only, force out, distinct', 1, 1, 'ordr_subtotal', 'distinct', None, False),
    ('190 only, CC only, force out, rows', 1, 1, 'ordr_subtotal', 'rows', None, False),
    ('190 only, CC only, force out, canceled 0', 1, 1, 'ordr_subtotal', 'distinct', None, True),
    ('KB 207, others 190, CC only, force out', 1, 1, 'ordr_subtotal', 'distinct', {'KB': 207}, False),
    ('KB 207, others 190, any src, force out', 0, 1, 'ordr_subtotal', 'distinct', {'KB': 207}, False),
    ('KB 207, others 190, CC only, force in', 1, 0, 'ordr_subtotal', 'distinct', {'KB': 207}, False),
]
say('%-42s %8s %12s' % ('variant', 'orders', 'KWD'))
for label, src, force, amt, cnt, codes, cx in VAR:
    o, a, per = totals(src, force, amt, cnt, codes, cx)
    say('%-42s %8d %12.3f' % (label, o, a))

say('')
say('per brand for: KB 207, others 190, CC only, force out, ORDR_SUBTOTAL, distinct')
o, a, per = totals(1, 1, 'ordr_subtotal', 'distinct', {'KB': 207}, False)
for code in ('PH', 'BK', 'KB', 'TB', 'SW'):
    if code in per:
        say('  %-3s orders %-5d rows %-5d amount %10.3f' % (code, per[code][0], per[code][1], per[code][2]))
say('  total orders %d, amount %.3f' % (o, a))

# =============================== B. quality team scope ==========================
say('')
say('=== B. QUALITY TEAM: which scope reproduces 91.36 / 100.00 / 85.73 / 88.98 ===')
WANT = (91.36, 100.00, 85.73, 88.98)
ATTR = {'IB AR': 9, 'IB EN': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3,
        'Complaint': 1, 'OB': 1}
rows = list(wb['Quality'].iter_rows(values_only=True))
starts = [i for i, v in enumerate(rows[1]) if v is not None and str(v).strip().lower() == 'agent id']


def dayof(v):
    if isinstance(v, datetime.datetime):
        d = v.date()
        if d.day == 12 and d.month != 12 and d.year == 2026:
            return datetime.date(d.year, 12, d.month)
        return d
    if isinstance(v, datetime.date):
        return v
    s = str(v or '').strip()
    if len(s) >= 10 and s[2] == '/' and s[5] == '/':
        try:
            return datetime.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
        except ValueError:
            return None
    if len(s) >= 10 and s[4] == '-':
        try:
            return datetime.date(int(s[0:4]), int(s[5:7]), int(s[8:10]))
        except ValueError:
            return None
    return None


def idx(hdr, *names):
    low = [h.lower() if h else '' for h in hdr]
    for nm in names:
        for i, h in enumerate(low):
            if h == nm:
                return i
    for nm in names:
        for i, h in enumerate(low):
            if nm in h:
                return i
    return None


recs = []
for n, s in enumerate(starts):
    if n > 1:
        break
    e = starts[n + 1] if n + 1 < len(starts) else len(rows[1])
    label = ''
    for i in range(s, -1, -1):
        if rows[0][i] is not None:
            label = str(rows[0][i]).strip()
            break
    hdr = [None if v is None else str(v).strip() for v in rows[1][s:e]]
    i_ag, i_dt = idx(hdr, 'agent id'), idx(hdr, 'call date', 'date')
    i_q, i_lg = idx(hdr, 'queue'), idx(hdr, 'language', 'kfg language', 'language master sheet')
    i_ti, i_tt = idx(hdr, 'title'), idx(hdr, 'targetype')
    i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
    for r in rows[2:]:
        try:
            if not float(r[s + i_ag]):
                continue
        except (TypeError, ValueError):
            continue
        d = dayof(r[s + i_dt])
        if d is None:
            continue
        q = str(r[s + i_q] or '').strip() if i_q is not None else ''
        lng = str(r[s + i_lg] or '').strip().lower() if i_lg is not None else ''
        low = q.lower()
        if 'whatsapp' in low:
            queue = 'WhatsApp'
        elif 'survey' in low:
            queue = 'Survey'
        elif 'cdm' in low:
            queue = 'CDM'
        elif 'sales' in low:
            queue = 'OB Sales'
        elif 'complaint' in low:
            queue = 'Complaint'
        elif low in ('kfg-ob', 'kfg ob'):
            queue = 'OB'
        elif low.startswith('kfg ib'):
            queue = 'IB EN' if lng.startswith('en') else 'IB AR'
        else:
            queue = q or 'none'
        recs.append({'blk': n + 1, 'd': d, 'q': queue,
                     'title': str(r[s + i_ti] or '').strip() if i_ti is not None else '',
                     'tt': str(r[s + i_tt] or '').strip() if i_tt is not None else '',
                     'bc': num(r[s + i_bc]), 'cc': num(r[s + i_cc]),
                     'ec': num(r[s + i_ec]), 'nc': num(r[s + i_nc])})
say('team records %d, %s..%s' % (len(recs), min(r['d'] for r in recs), max(r['d'] for r in recs)))
say('queues %s' % dict(collections.Counter(r['q'] for r in recs)))
say('titles %s' % dict(collections.Counter(r['title'] for r in recs)))
say('target types %s' % dict(collections.Counter(r['tt'] for r in recs)))


def figures(rs):
    calls = len(rs)
    if not calls:
        return None
    bc = sum(1 for r in rs if r['bc'] > 0)
    cc = sum(1 for r in rs if r['cc'] > 0)
    ec = sum(1 for r in rs if r['ec'] > 0)
    ncs = sum(r['nc'] for r in rs)
    den = sum(ATTR.get(r['q'], 1) for r in rs)
    return (100 * (1 - bc / calls), 100 * (1 - cc / calls),
            100 * (1 - ec / calls), 100 * (1 - ncs / den) if den else 0.0)


QUEUE_SETS = {
    'all queue values': None,
    'the six he shows': {'IB AR', 'IB EN', 'CDM', 'OB Sales', 'Survey', 'WhatsApp'},
    'six + complaint': {'IB AR', 'IB EN', 'CDM', 'OB Sales', 'Survey', 'WhatsApp', 'Complaint'},
    'six without CDM': {'IB AR', 'IB EN', 'OB Sales', 'Survey', 'WhatsApp'},
    'six without survey': {'IB AR', 'IB EN', 'CDM', 'OB Sales', 'WhatsApp'},
    'six without OB sales': {'IB AR', 'IB EN', 'CDM', 'Survey', 'WhatsApp'},
    'six without whatsapp': {'IB AR', 'IB EN', 'CDM', 'OB Sales', 'Survey'},
    'six without IB EN': {'IB AR', 'CDM', 'OB Sales', 'Survey', 'WhatsApp'},
    'six without IB AR': {'IB EN', 'CDM', 'OB Sales', 'Survey', 'WhatsApp'},
    'IB only': {'IB AR', 'IB EN'},
}
TITLE_SETS = {'any title': None, 'OP only': {'OP'}, 'QA only': {'QA'}}
TT_SETS = {'any type': None,
           'agent level only': {'Manual Agent Level'},
           'agent + program': {'Manual Agent Level', 'Manual Program Level'},
           'no extra target': {'Manual Agent Level', 'Manual Program Level',
                               'Manual Coaching', 'Manual Side by Side'}}
WIN = {'every date': None,
       'December': (datetime.date(2026, 12, 1), datetime.date(2026, 12, 31)),
       'to 13 Dec': (datetime.date(2026, 11, 1), datetime.date(2026, 12, 13)),
       'to 21 Dec': (datetime.date(2026, 11, 1), datetime.date(2026, 12, 21)),
       'to 27 Dec': (datetime.date(2026, 11, 1), datetime.date(2026, 12, 27)),
       'from 14 Dec': (datetime.date(2026, 12, 14), datetime.date(2026, 12, 31))}
BLK = {'both team tables': None, 'big table only': {1}, 'whatsapp only': {2}}

hits, near = [], []
for qn, qs in QUEUE_SETS.items():
    for tn, ts in TITLE_SETS.items():
        for un, us in TT_SETS.items():
            for wn, ws in WIN.items():
                for bn, bs in BLK.items():
                    rs = [r for r in recs
                          if (qs is None or r['q'] in qs)
                          and (ts is None or r['title'] in ts)
                          and (us is None or r['tt'] in us)
                          and (ws is None or ws[0] <= r['d'] <= ws[1])
                          and (bs is None or r['blk'] in bs)]
                    f = figures(rs)
                    if not f:
                        continue
                    d = sum(abs(f[i] - WANT[i]) for i in range(4))
                    item = (d, qn, tn, un, wn, bn, len(rs), f)
                    near.append(item)
                    if all(abs(f[i] - WANT[i]) <= 0.05 for i in range(4)):
                        hits.append(item)
near.sort(key=lambda x: x[0])
say('')
say('exact matches: %d' % len(hits))
for d, qn, tn, un, wn, bn, n, f in hits:
    say('  HIT %-20s | %-8s | %-16s | %-10s | %-16s | calls %d -> %.2f %.2f %.2f %.2f'
        % (qn, tn, un, wn, bn, n, f[0], f[1], f[2], f[3]))
say('closest 12:')
for d, qn, tn, un, wn, bn, n, f in near[:12]:
    say('  %.3f %-20s | %-8s | %-16s | %-10s | %-16s | calls %d -> %.2f %.2f %.2f %.2f'
        % (d, qn, tn, un, wn, bn, n, f[0], f[1], f[2], f[3]))

say('')
say('=== C. QA team: Title x day window sweep (BC CC EC NC) ===')
for title in ('QA', 'OP', None):
    for last in range(10, 29):
        rs = [r for r in recs
              if (title is None or r['title'] == title)
              and r['d'] <= datetime.date(2026, 12, last)]
        f = figures(rs)
        if not f:
            continue
        d = sum(abs(f[i] - WANT[i]) for i in range(4))
        if d < 0.6:
            say('  %-4s to %2d Dec calls %-4d -> %.2f %.2f %.2f %.2f  (dist %.3f)'
                % (title or 'any', last, len(rs), f[0], f[1], f[2], f[3], d))

print('\n'.join(out))
