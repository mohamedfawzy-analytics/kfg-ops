"""Read-only probe of the workbook's Quality and OB tabs.

It answers one question: what exactly do those tabs carry, so the QA and OB
importers can be written against the real columns instead of a guess. It writes
nothing and prints nothing on the runner: its whole report goes to the private
diagnostics sink.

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


def show(v):
    if v is None:
        return None
    s = str(v)
    return s[:44]


def cells(row, n=30):
    return [show(x) for x in list(row)[:n]]


wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
say('sheets (%d):' % len(wb.sheetnames), ' | '.join(wb.sheetnames))


def blocks(rows):
    """Header rows inside one sheet: a row of mostly text whose next row is
    mostly filled. A sheet that stacks several tables is read as several tables."""
    found = []
    for i in range(len(rows) - 1):
        r, nxt = rows[i], rows[i + 1]
        vals = [v for v in r if v is not None]
        if len(vals) < 4:
            continue
        texts = [v for v in vals if isinstance(v, str) and len(str(v).strip()) > 1]
        if len(texts) < max(3, len(vals) // 2):
            continue
        nxt_filled = [v for v in nxt if v is not None]
        if len(nxt_filled) < max(3, len(vals) // 2):
            continue
        if len(nxt_filled) < 3:
            continue
        found.append(i)
    return found


for name in wb.sheetnames:
    up = name.upper()
    if not (up.startswith('QA') or 'QUALITY' in up):
        continue
    rows = list(wb[name].iter_rows(values_only=True))
    say('')
    say('=== %s === rows %d cols %d' % (name, len(rows), max((len(r) for r in rows), default=0)))
    for i, r in enumerate(rows[:2]):
        say('  row%d:' % (i + 1), cells(r))
    heads = blocks(rows)
    say('  header-row candidates (1-based):', [h + 1 for h in heads])
    for h in heads:
        say('  --- header at row %d: %s' % (h + 1, cells(rows[h])))
        for k in (1, 2):
            if h + k < len(rows):
                say('      data row %d: %s' % (h + k + 1, cells(rows[h + k])))
        # column profile of the block, up to the next header
        stop = next((x for x in heads if x > h), len(rows))
        body = rows[h + 1:stop]
        width = max((len(r) for r in rows[h:stop]), default=0)
        for c in range(width):
            vals = [r[c] for r in body if c < len(r) and r[c] is not None]
            if not vals:
                continue
            kinds = collections.Counter(type(v).__name__ for v in vals)
            line = '      col %d: n=%d %s' % (c + 1, len(vals), dict(kinds))
            dates = [dateof(v) for v in vals if isdate(v)]
            if dates:
                line += ' dates %s..%s' % (min(dates), max(dates))
            nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if nums:
                line += ' num %.3f..%.3f' % (min(nums), max(nums))
            uniq = collections.Counter(str(v).strip() for v in vals)
            if len(uniq) <= 10:
                line += ' values %s' % dict(uniq.most_common(10))
            elif len(uniq) <= 60:
                line += ' distinct %d' % len(uniq)
            say(line)

# ---- OB tabs: which filter reproduces his 3,767 orders / 25,783.382 KWD --------
OB = ['PH OB', 'BK OB', 'KB OB', 'TB OB', 'Sub OB']
say('')
say('=== OB TABS ===')
tot = collections.defaultdict(lambda: [0, 0.0])
for sn in OB:
    if sn not in wb.sheetnames:
        say('  %s: missing' % sn)
        continue
    rows = list(wb[sn].iter_rows(values_only=True))
    hdr = [str(x).strip() for x in rows[0]]
    low = [h.lower() for h in hdr]
    say('  %s: rows %d' % (sn, len(rows) - 1))
    say('    header:', hdr[:40])
    if len(rows) > 1:
        say('    sample:', cells(rows[1]))
    if len(rows) > 2:
        say('    sample2:', cells(rows[2]))

    def col(*names):
        for n in names:
            if n in low:
                return low.index(n)
        return None

    ci_type = col('comp_typeid', 'comp type id')
    ci_amt = col('comp_amount', 'ordr_subtotal', 'amount')
    ci_ord = col('orders', 'order_no', 'order id', 'ordr_id')
    ci_date = col('dob', 'order date', 'date')
    ci_src = col('src_name', 'src name')
    ci_status = col('orderstatus', 'order status')
    say('    cols: type=%s amount=%s order=%s date=%s src=%s status=%s'
        % (ci_type, ci_amt, ci_ord, ci_date, ci_src, ci_status))
    want = 207 if sn == 'KB OB' else 190
    if ci_type is not None:
        say('    comp_typeid values:',
            dict(collections.Counter(str(r[ci_type]) for r in rows[1:] if r[ci_type] is not None).most_common(8)))
    if ci_src is not None:
        say('    src values:', dict(collections.Counter(str(r[ci_src]) for r in rows[1:]).most_common(6)))
    if ci_status is not None:
        say('    status values:', dict(collections.Counter(str(r[ci_status]) for r in rows[1:]).most_common(6)))
    if ci_date is not None:
        ds = [dateof(r[ci_date]) for r in rows[1:] if isdate(r[ci_date])]
        if ds:
            say('    dates %s..%s' % (min(ds), max(ds)))
    if ci_type is None:
        continue
    for label, pred in (
            ('all_rows_type', lambda r: True),
            ('exclude_force_closed', lambda r: str(r[ci_status] or '').strip().lower() != 'force closed'),
            ('closed_only', lambda r: str(r[ci_status] or '').strip().lower() == 'closed'),
            ('cc+notforce', lambda r: str(r[ci_src] or '').strip() == 'Call Center (Default)'
             and str(r[ci_status] or '').strip().lower() != 'force closed'),
    ):
        if ci_status is None and 'closed' in label:
            continue
        if ci_src is None and 'cc+' in label:
            continue
        ids = set()
        amt = 0.0
        nrows = 0
        amt_sub = 0.0
        for r in rows[1:]:
            if r[ci_type] is None:
                continue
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
        variants = (len(ids) or nrows, round(amt, 3), nrows)
        say('    %-22s distinct_orders=%s amount=%.3f rows=%d' % ((label,) + variants))
        tot[label][0] += variants[0]
        tot[label][1] += variants[1]
say('')
say('OB totals across the five tabs (orders, amount):')
for label, v in tot.items():
    say('  %-22s %s orders  %.3f KWD' % (label, v[0], v[1]))

print('\n'.join(out))
