"""Read-only probe #3: the team side of the Quality tab, by Title / TargeType /
Queue, so the exact row set behind his QA Team figures can be identified.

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


def queue_of(label, qcell, lang):
    q = (str(qcell) if qcell is not None else '').strip().lower()
    lab = (label or '').strip().lower()
    lng = (str(lang) if lang is not None else '').strip().lower()
    if 'whatsapp' in q or 'whatsapp' in lab:
        return 'WhatsApp'
    if 'survey' in q or 'survey' in lab:
        return 'Survey'
    if 'cdm' in q or 'cdm' in lab:
        return 'CDM'
    if 'sales' in q or 'sales' in lab:
        return 'OB Sales'
    if 'inbound' in lab or q.startswith('kfg ib') or ' ib' in q:
        return 'IB EN' if lng.startswith('en') else 'IB AR'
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
for n, (label, s, e, hdr) in enumerate(blocks):
    i_ag = idx(hdr, 'agent id')
    i_dt = idx(hdr, 'call date', 'date')
    i_q = idx(hdr, 'queue')
    i_lg = idx(hdr, 'language', 'kfg language', 'language master sheet')
    i_ti = idx(hdr, 'title')
    i_tt = idx(hdr, 'targetype')
    i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
    for r in rows[2:]:
        if s + i_ag >= len(r):
            continue
        try:
            if not float(r[s + i_ag]):
                continue
        except (TypeError, ValueError):
            continue
        dv = r[s + i_dt]
        if not isdate(dv):
            continue
        recs.append({
            'blk': n + 1, 'label': label, 'side': 'team' if n < 2 else 'kfg',
            'd': dateof(dv),
            'q': queue_of(label, r[s + i_q] if i_q is not None else None,
                          r[s + i_lg] if i_lg is not None else None),
            'title': str(r[s + i_ti] or '').strip() if i_ti is not None else '',
            'tt': str(r[s + i_tt] or '').strip() if i_tt is not None else '',
            'bc': num(r[s + i_bc]), 'cc': num(r[s + i_cc]),
            'ec': num(r[s + i_ec]), 'nc': num(r[s + i_nc]),
        })
say('records: %d (team %d, kfg %d)' % (len(recs), sum(1 for r in recs if r['side'] == 'team'),
                                       sum(1 for r in recs if r['side'] == 'kfg')))
say('dates: %s..%s' % (min(r['d'] for r in recs), max(r['d'] for r in recs)))


def pct(rs):
    calls = len(rs)
    if not calls:
        return 'no rows'
    bc = sum(1 for r in rs if r['bc'] > 0)
    cc = sum(1 for r in rs if r['cc'] > 0)
    ec = sum(1 for r in rs if r['ec'] > 0)
    nc = sum(r['nc'] for r in rs)
    den = sum(calls * ATTR.get(r['q'], 1) for r in rs)
    return ('calls %-4d BC %.2f CC %.2f EC %.2f NC %.2f'
            % (calls, 100 * (1 - bc / calls), 100 * (1 - cc / calls),
               100 * (1 - ec / calls), 100 * (1 - nc / den) if den else 0))


say('')
say('=== every row of each side ===')
for side in ('team', 'kfg'):
    say('%-5s %s' % (side, pct([r for r in recs if r['side'] == side])))

say('')
say('=== team, split by Title ===')
for key in sorted({r['title'] for r in recs if r['side'] == 'team'}):
    say('  %-8s %s' % (key, pct([r for r in recs if r['side'] == 'team' and r['title'] == key])))

say('')
say('=== team, split by TargeType ===')
for key in sorted({r['tt'] for r in recs if r['side'] == 'team'}):
    say('  %-22s %s' % (key, pct([r for r in recs if r['side'] == 'team' and r['tt'] == key])))

say('')
say('=== team, by block and queue ===')
for b in (1, 2):
    for q in sorted({r['q'] for r in recs if r['blk'] == b}, key=lambda x: str(x)):
        say('  block %d %-9s %s' % (b, q, pct([r for r in recs if r['blk'] == b and r['q'] == q])))

say('')
say('=== kfg, by block ===')
for b in range(3, len(blocks) + 1):
    say('  block %d %-20s %s' % (b, blocks[b - 1][0], pct([r for r in recs if r['blk'] == b])))

say('')
say('=== candidates: team rows restricted by date / title / targtype ===')
import itertools
cands = {
    'all': lambda r: True,
    'title OP': lambda r: r['title'] == 'OP',
    'title QA': lambda r: r['title'] == 'QA',
    'no extra target': lambda r: r['tt'] != 'Manual Extra Trget',
    'dec only': lambda r: r['d'] >= datetime.date(2026, 12, 1),
    'to 13 dec': lambda r: datetime.date(2026, 12, 1) <= r['d'] <= datetime.date(2026, 12, 13),
    'to 21 dec': lambda r: datetime.date(2026, 12, 1) <= r['d'] <= datetime.date(2026, 12, 21),
    'to 27 dec': lambda r: datetime.date(2026, 12, 1) <= r['d'] <= datetime.date(2026, 12, 27),
    'mapped only': lambda r: r['q'] is not None,
    'OP mapped dec': lambda r: r['title'] == 'OP' and r['q'] is not None and r['d'] >= datetime.date(2026, 12, 1),
}
for name, f in cands.items():
    say('  %-16s %s' % (name, pct([r for r in recs if r['side'] == 'team' and f(r)])))
say('')
say('=== candidates: kfg rows restricted by date ===')
for name, f in cands.items():
    say('  %-16s %s' % (name, pct([r for r in recs if r['side'] == 'kfg' and f(r)])))

print('\n'.join(out))
