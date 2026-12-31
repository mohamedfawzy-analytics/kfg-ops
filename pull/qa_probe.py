"""Read-only probe of the workbook's QA and OB tabs.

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


wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
say('sheets:', ' | '.join(wb.sheetnames))


def cells(v, n=40):
    return [(str(x)[:48] if x is not None else None) for x in list(v)[:n]]


def isdate(v):
    return isinstance(v, (datetime.datetime, datetime.date))


def dateof(v):
    return v.date() if isinstance(v, datetime.datetime) else v


for name in wb.sheetnames:
    up = name.upper()
    if not (up.startswith('QA') or 'QUALITY' in up or up in ('TARGETS', 'TARGET')):
        continue
    ws = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    say('')
    say('=== %s === rows %d cols %d' % (name, len(rows), len(rows[0]) if rows else 0))
    for i, r in enumerate(rows[:3]):
        say('  row%d:' % (i + 1), cells(r))
    body = rows[1:]
    # per column: filled count, type mix, small value sets, date range
    width = max((len(r) for r in rows), default=0)
    for c in range(width):
        vals = [r[c] for r in body if c < len(r) and r[c] is not None]
        if not vals:
            continue
        kinds = collections.Counter(type(v).__name__ for v in vals)
        line = '  col %d: n=%d %s' % (c + 1, len(vals), dict(kinds))
        dates = [dateof(v) for v in vals if isdate(v)]
        if dates:
            line += ' dates %s..%s' % (min(dates), max(dates))
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if nums and not dates:
            line += ' num min %.4f max %.4f' % (min(nums), max(nums))
        uniq = collections.Counter(str(v).strip() for v in vals)
        if len(uniq) <= 12:
            line += ' values %s' % dict(uniq.most_common(12))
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
        say('    sample2:', cells(rows[2]) if len(rows) > 2 else None)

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
    types = collections.Counter(str(r[ci_type]) for r in rows[1:] if ci_type is not None and r[ci_type] is not None)
    say('    comp_typeid values:', dict(types.most_common(8)))
    if ci_src is not None:
        say('    src values:', dict(collections.Counter(str(r[ci_src]) for r in rows[1:]).most_common(6)))
    if ci_status is not None:
        say('    status values:', dict(collections.Counter(str(r[ci_status]) for r in rows[1:]).most_common(6)))
    # candidate totals over every date, and over 1..31 Dec 2026
    variants = {}
    for label, keep in (
            ('type_only', lambda r: True),
            ('type+closed', None),
    ):
        pass
    for label, pred in (
            ('all_rows_type', lambda r: True),
            ('exclude_force_closed', lambda r: str(r[ci_status] or '').strip().lower() != 'force closed'),
            ('closed_only', lambda r: str(r[ci_status] or '').strip().lower() == 'closed'),
            ('call_center_only', lambda r: str(r[ci_src] or '').strip() == 'Call Center (Default)'),
            ('cc+notforce', lambda r: str(r[ci_src] or '').strip() == 'Call Center (Default)'
             and str(r[ci_status] or '').strip().lower() != 'force closed'),
    ):
        if ci_status is None and 'closed' in label:
            continue
        if ci_src is None and 'call_center' in label or (ci_src is None and 'cc+' in label):
            continue
        ids = set()
        amt = 0.0
        nrows = 0
        for r in rows[1:]:
            if ci_type is None or r[ci_type] is None:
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
        variants[label] = (len(ids) or nrows, round(amt, 3), nrows)
        say('    %-20s distinct_orders=%s amount=%.3f rows=%d' % ((label,) + variants[label]))
        for k in ('orders', 'amount'):
            pass
    for label, v in variants.items():
        tot[label][0] += v[0]
        tot[label][1] += v[1]
say('')
say('OB totals across the five tabs (orders, amount):')
for label, v in tot.items():
    say('  %-20s %s orders  %.3f KWD' % (label, v[0], v[1]))

# ---- QA: what each candidate formula gives, by queue and source -----------------
say('')
say('=== QA CANDIDATES ===')
say('(queue = whatever the queue/skill/team column carries; BC/CC/EC/NC from the metric columns)')


def qa_sheet(name):
    if name not in wb.sheetnames:
        return None
    rows = list(wb[name].iter_rows(values_only=True))
    return rows


for name in wb.sheetnames:
    if not name.upper().startswith('QA'):
        continue
    rows = qa_sheet(name)
    if not rows:
        continue
    hdr = [str(x).strip() for x in rows[0]]
    low = [h.lower() for h in hdr]
    say('')
    say('%s header: %s' % (name, hdr[:40]))
    for token in ('bc', 'cc', 'ec', 'nc', 'euc', 'queue', 'skill', 'agent', 'login', 'date', 'team', 'language', 'lang'):
        hits = [hdr[i] for i, h in enumerate(low) if token in h]
        if hits:
            say('  columns carrying %r: %s' % (token, hits))
