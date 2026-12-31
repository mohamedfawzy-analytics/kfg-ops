"""Read-only probe #4: the team side's Call Date values (text vs real dates) and
the OB tabs' totals, so both importers can be written against the real shape.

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


wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
rows = list(wb['Quality'].iter_rows(values_only=True))
starts = [i for i, v in enumerate(rows[1]) if v is not None and str(v).strip().lower() == 'agent id']
blocks = []
for n, s in enumerate(starts):
    e = starts[n + 1] if n + 1 < len(starts) else len(rows[1])
    label = None
    for i in range(s, -1, -1):
        if rows[0][i] is not None:
            label = str(rows[0][i]).strip()
            break
    hdr = [None if v is None else str(v).strip() for v in rows[1][s:e]]
    blocks.append((label, s, e, hdr))

ATTR = {'IB AR': 9, 'IB EN': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3}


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


# ---- block 1 and 2: what the Call Date column actually holds -------------------
for n in (0, 1):
    label, s, e, hdr = blocks[n]
    i_dt = idx(hdr, 'call date', 'date')
    vals = [r[s + i_dt] for r in rows[2:] if s + i_dt < len(r) and r[s + i_dt] is not None]
    kinds = collections.Counter(type(v).__name__ for v in vals)
    say('block %d %r call-date kinds: %s' % (n + 1, label, dict(kinds)))
    texts = collections.Counter(str(v).strip() for v in vals if isinstance(v, str))
    say('  text values (%d distinct), top 40: %s' % (len(texts), dict(texts.most_common(40))))
    dts = collections.Counter(dateof(v).isoformat() for v in vals if isdate(v))
    say('  real dates (%d distinct), top 40: %s' % (len(dts), dict(sorted(dts.items())[:40])))

# ---- team side: every row, with the metrics, split by how the date is stored ---
team = []
for n in (0, 1):
    label, s, e, hdr = blocks[n]
    i_ag, i_dt = idx(hdr, 'agent id'), idx(hdr, 'call date', 'date')
    i_q, i_lg = idx(hdr, 'queue'), idx(hdr, 'language', 'kfg language', 'language master sheet')
    i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
    for r in rows[2:]:
        try:
            if not float(r[s + i_ag]):
                continue
        except (TypeError, ValueError):
            continue
        dv = r[s + i_dt]
        q = (str(r[s + i_q]) if i_q is not None and s + i_q < len(r) else '') or ''
        lng = (str(r[s + i_lg]) if i_lg is not None and s + i_lg < len(r) else '') or ''
        ql = q.strip().lower()
        lab = (label or '').lower()
        if 'whatsapp' in ql or 'whatsapp' in lab:
            queue = 'WhatsApp'
        elif 'survey' in ql:
            queue = 'Survey'
        elif 'cdm' in ql:
            queue = 'CDM'
        elif 'sales' in ql:
            queue = 'OB Sales'
        elif 'ib' in ql:
            queue = 'IB EN' if lng.strip().lower().startswith('en') else 'IB AR'
        else:
            queue = q.strip() or None
        team.append({'blk': n + 1, 'kind': type(dv).__name__, 'raw': dv, 'q': queue,
                     'bc': num(r[s + i_bc]), 'cc': num(r[s + i_cc]),
                     'ec': num(r[s + i_ec]), 'nc': num(r[s + i_nc])})
say('')
say('team rows with an agent id: %d' % len(team))


def pct(rs):
    calls = len(rs)
    if not calls:
        return 'no rows'
    bc = sum(1 for r in rs if r['bc'] > 0)
    cc = sum(1 for r in rs if r['cc'] > 0)
    ec = sum(1 for r in rs if r['ec'] > 0)
    ncs = sum(r['nc'] for r in rs)
    den = sum(ATTR.get(r['q'], 1) for r in rs)
    return ('calls %-5d BC %.2f CC %.2f EC %.2f NC %.2f  (bc %d ec %d ncsum %d den %d)'
            % (calls, 100 * (1 - bc / calls), 100 * (1 - cc / calls), 100 * (1 - ec / calls),
               100 * (1 - ncs / den) if den else 0, bc, ec, ncs, den))


say('  all rows            %s' % pct(team))
say('  text dates only     %s' % pct([r for r in team if r['kind'] == 'str']))
say('  real dates only     %s' % pct([r for r in team if r['kind'] != 'str']))
say('  no date (time 0)    %s' % pct([r for r in team if r['kind'] == 'time']))
say('')
say('  by queue (all rows):')
for q in sorted({str(r['q']) for r in team}):
    say('    %-10s %s' % (q, pct([r for r in team if str(r['q']) == q])))

# ---- OB tabs ------------------------------------------------------------------
say('')
say('=== OB tabs ===')
OB = ['PH OB', 'BK OB', 'KB OB', 'TB OB', 'Sub OB']
tot = collections.defaultdict(lambda: [0, 0.0])
for sn in OB:
    if sn not in wb.sheetnames:
        say('  %s missing' % sn)
        continue
    rows_o = list(wb[sn].iter_rows(values_only=True))
    hdr = [str(x).strip() for x in rows_o[0]]
    low = [h.lower() for h in hdr]
    say('  %s rows %d' % (sn, len(rows_o) - 1))
    say('    header: %s' % hdr[:30])
    if len(rows_o) > 1:
        say('    sample: %s' % [None if v is None else str(v)[:28] for v in rows_o[1][:30]])

    def col(*names):
        for nm in names:
            if nm in low:
                return low.index(nm)
        return None

    ci_type = col('comp_typeid')
    ci_amt = col('comp_amount', 'ordr_subtotal')
    ci_ord = col('orders')
    ci_date = col('dob', 'order date')
    ci_src = col('src_name')
    ci_st = col('orderstatus')
    say('    idx type=%s amt=%s ord=%s date=%s src=%s status=%s' % (ci_type, ci_amt, ci_ord, ci_date, ci_src, ci_st))
    if ci_type is not None:
        say('    comp_typeid: %s' % dict(collections.Counter(str(r[ci_type]) for r in rows_o[1:] if r[ci_type] is not None).most_common(6)))
    if ci_st is not None:
        say('    status: %s' % dict(collections.Counter(str(r[ci_st]) for r in rows_o[1:]).most_common(6)))
    if ci_src is not None:
        say('    src: %s' % dict(collections.Counter(str(r[ci_src]) for r in rows_o[1:]).most_common(4)))
    if ci_date is not None:
        ds = [dateof(r[ci_date]) for r in rows_o[1:] if isdate(r[ci_date])]
        if ds:
            say('    dates %s..%s (%d dated rows)' % (min(ds), max(ds), len(ds)))
    want = 207 if sn == 'KB OB' else 190
    if ci_type is None:
        continue
    for label, pred in (('type only', lambda r: True),
                        ('type + not force', lambda r: str(r[ci_st] or '').strip().lower() != 'force closed')):
        ids, amt, nrows, amt_sub = set(), 0.0, 0, 0.0
        for r in rows_o[1:]:
            try:
                if float(r[ci_type]) != want:
                    continue
            except (TypeError, ValueError):
                continue
            if not pred(r):
                continue
            nrows += 1
            if ci_amt is not None and isinstance(r[ci_amt], (int, float)):
                amt += float(r[ci_amt])
            if ci_ord is not None:
                ids.add(str(r[ci_ord]))
        say('    %-18s distinct_orders=%-5d rows=%-5d amount=%.3f' % (label, len(ids), nrows, amt))
        if label == 'type only':
            tot['orders'] += len(ids)
            tot['amount'] += amt
say('')
say('OB total across the five tabs (COMP_TYPEID 190 / 207, every row): %.3f KWD, %d distinct orders'
    % (tot['amount'], tot['orders']))

print('\n'.join(out))
