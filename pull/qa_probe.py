"""Read-only probe of the workbook's Quality tab: blocks, columns, and the
candidate figures under his DAX rules.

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


wb = openpyxl.load_workbook(XL, data_only=True, read_only=True)
rows = list(wb['Quality'].iter_rows(values_only=True))
say('Quality rows %d cols %d' % (len(rows), max(len(r) for r in rows)))
say('row1: %s' % [None if v is None else str(v) for v in rows[0]])
say('row2: %s' % [None if v is None else str(v) for v in rows[1]])

# ---- blocks: every 'Agent ID' in the header row starts one ----------------------
starts = [i for i, v in enumerate(rows[1]) if v is not None and str(v).strip().lower() == 'agent id']
say('block starts (0-based):', starts)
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
    say('')
    say('=== block %d: %r cols %d..%d' % (n + 1, label, s + 1, e))
    say('    header: %s' % hdr)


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


def num(v):
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
    except ValueError:
        return 0.0


ATTR = {'IB': 9, 'WhatsApp': 2, 'OB Sales': 4, 'CDM': 2, 'Survey': 3}


def queue_of(label, qcell, lang):
    q = (str(qcell) if qcell is not None else '').strip()
    lab = (label or '').strip().lower()
    lng = (str(lang) if lang is not None else '').strip().lower()
    if 'whatsapp' in q.lower() or 'whatsapp' in lab:
        return 'WhatsApp'
    if 'survey' in q.lower() or 'survey' in lab:
        return 'Survey'
    if 'cdm' in q.lower() or 'cdm' in lab:
        return 'CDM'
    if 'sales' in q.lower() or 'sales' in lab:
        return 'OB Sales'
    if 'inbound' in lab or 'ib' in q.lower():
        return 'IB EN' if lng.startswith('en') else 'IB AR'
    return None


for n, (label, s, e, hdr) in enumerate(blocks):
    i_ag = idx(hdr, 'agent id')
    i_dt = idx(hdr, 'call date', 'date')
    i_q = idx(hdr, 'queue')
    i_lg = idx(hdr, 'language', 'kfg language', 'language master sheet')
    i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
    say('')
    say('=== block %d %r: agent=%s date=%s queue=%s lang=%s bc=%s cc=%s ec=%s nc=%s'
        % (n + 1, label, i_ag, i_dt, i_q, i_lg, i_bc, i_cc, i_ec, i_nc))
    if i_ag is None or i_dt is None:
        continue
    per = collections.defaultdict(lambda: {'calls': 0, 'bc': 0, 'cc': 0, 'ec': 0, 'nc': 0,
                                           'bcs': 0.0, 'ccs': 0.0, 'ecs': 0.0, 'ncs': 0.0})
    dates = []
    for r in rows[2:]:
        if s + i_ag >= len(r):
            continue
        ag = r[s + i_ag]
        try:
            agn = float(ag)
        except (TypeError, ValueError):
            continue
        if not agn:
            continue
        dv = r[s + i_dt] if s + i_dt < len(r) else None
        if not isdate(dv):
            continue
        d = dateof(dv)
        dates.append(d)
        q = queue_of(label, r[s + i_q] if i_q is not None and s + i_q < len(r) else None,
                     r[s + i_lg] if i_lg is not None and s + i_lg < len(r) else None)
        c = per[q or 'unmapped']
        c['calls'] += 1
        for key, ii in (('bc', i_bc), ('cc', i_cc), ('ec', i_ec), ('nc', i_nc)):
            if ii is None:
                continue
            v = num(r[s + ii] if s + ii < len(r) else None)
            c[key] += 1 if v > 0 else 0
            c[key + 's'] += v
    say('    rows with an agent and a date: %d, dates %s..%s'
        % (len(dates), min(dates) if dates else None, max(dates) if dates else None))
    for q in sorted(per):
        c = per[q]
        attr = ATTR.get(q)
        line = ('    %-9s calls=%-5d BC>0=%-4d CC>0=%-4d EC>0=%-4d NC>0=%-4d'
                ' | sums BC=%.0f CC=%.0f EC=%.0f NC=%.0f'
                % (q, c['calls'], c['bc'], c['cc'], c['ec'], c['nc'],
                   c['bcs'], c['ccs'], c['ecs'], c['ncs']))
        say(line)
        if c['calls']:
            say('              pct(1-n/calls): BC %.2f CC %.2f EC %.2f NC %.2f'
                % (100 * (1 - c['bc'] / c['calls']), 100 * (1 - c['cc'] / c['calls']),
                   100 * (1 - c['ec'] / c['calls']), 100 * (1 - c['nc'] / c['calls'])))
            if attr:
                say('              pct(1-sum/(calls*%d)): BC %.2f CC %.2f EC %.2f NC %.2f'
                    % (attr, 100 * (1 - c['bcs'] / (c['calls'] * attr)),
                       100 * (1 - c['ccs'] / (c['calls'] * attr)),
                       100 * (1 - c['ecs'] / (c['calls'] * attr)),
                       100 * (1 - c['ncs'] / (c['calls'] * attr))))

# ---- what a whole-source total would be (all blocks of one side) ---------------
say('')
say('=== source totals (all dates) ===')
for side, want in (('team', (0, 1)), ('client', tuple(range(2, len(blocks))))):
    tot = {'calls': 0, 'bc': 0, 'cc': 0, 'ec': 0, 'nc': 0, 'bcs': 0.0, 'ccs': 0.0, 'ecs': 0.0, 'ncs': 0.0}
    for n in want:
        if n >= len(blocks):
            continue
        label, s, e, hdr = blocks[n]
        i_ag, i_dt = idx(hdr, 'agent id'), idx(hdr, 'call date', 'date')
        i_bc, i_cc, i_ec, i_nc = idx(hdr, 'bc'), idx(hdr, 'cc'), idx(hdr, 'ec'), idx(hdr, 'nc')
        if i_ag is None or i_dt is None:
            continue
        for r in rows[2:]:
            try:
                if not float(r[s + i_ag]):
                    continue
            except (TypeError, ValueError, IndexError):
                continue
            if not isdate(r[s + i_dt]):
                continue
            tot['calls'] += 1
            for key, ii in (('bc', i_bc), ('cc', i_cc), ('ec', i_ec), ('nc', i_nc)):
                if ii is None:
                    continue
                v = num(r[s + ii])
                tot[key] += 1 if v > 0 else 0
                tot[key + 's'] += v
    if tot['calls']:
        say('%s: calls %d' % (side, tot['calls']))
        say('  1-n/calls: BC %.2f CC %.2f EC %.2f NC %.2f'
            % (100 * (1 - tot['bc'] / tot['calls']), 100 * (1 - tot['cc'] / tot['calls']),
               100 * (1 - tot['ec'] / tot['calls']), 100 * (1 - tot['nc'] / tot['calls'])))
        say('  sums: BC %.0f CC %.0f EC %.0f NC %.0f' % (tot['bcs'], tot['ccs'], tot['ecs'], tot['ncs']))

# ---- the target tab, as it reads now -------------------------------------------
say('')
say('=== Targets tab ===')
if 'Targets' in wb.sheetnames:
    for r in wb['Targets'].iter_rows(values_only=True):
        say('  ', [None if v is None else str(v) for v in r])

print('\n'.join(out))
