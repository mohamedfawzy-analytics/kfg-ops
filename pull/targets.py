"""Dashboard thresholds from the optional Metric | Target tab.

These are status thresholds only. The date-and-brand AOV inputs remain in GCA
Target, and the separate WBR workbook keeps owning its presentation targets.
"""
import json
import math
import re

TAB_NAMES = {'target', 'targets', 'تارجت'}
METRICS = {
    'aht': ('aht', 'aht by brand'),
    'gca': ('gca', 'gca by brand'),
    'fte': ('fte', 'fte % by queue', 'fte by queue'),
    'hold': ('hold', 'hold %'),
    'adherence': ('adherence',),
    'conformance': ('conformance',),
    'absenteeism': ('absenteeism', 'absence rate'),
    'wa_reply': ('avg responded per reply', 'whatsapp avg responded per reply', 'whatsapp reply'),
    'wa_first': ('avg first respond', 'whatsapp avg first respond', 'whatsapp first response'),
}
SECONDS = {'aht', 'wa_reply', 'wa_first'}


def norm(value):
    text = ' '.join(str(value or '').strip().casefold().split())
    return re.sub(r'\s*\((sec|seconds|%)\)$', '', text)


def read(wb):
    names = [n for n in wb.sheetnames if norm(n) in TAB_NAMES]
    if not names:
        return None
    if len(names) != 1:
        raise ValueError('Keep exactly one dashboard target tab (Target / Targets / تارجت).')
    rows = wb[names[0]].iter_rows()
    headers = [norm(c.value) for c in next(rows, [])]
    if headers.count('metric') != 1 or headers.count('target') != 1:
        raise ValueError('Target tab needs one Metric and one Target header on row 1.')
    mi, ti = headers.index('metric'), headers.index('target')
    keys = {label: key for key, aliases in METRICS.items() for label in aliases}
    out = {}
    for i, row in enumerate(rows, 2):
        label, cell = row[mi], row[ti]
        if not label.value and cell.value is None:
            continue
        key = keys.get(norm(label.value))
        if not key:
            raise ValueError(f'Target row {i}: unknown dashboard metric {label.value!r}.')
        if key in out:
            raise ValueError(f'Target row {i}: duplicate metric {label.value!r}.')
        value = cell.value
        try:
            if isinstance(value, bool) or value is None:
                raise ValueError
            if isinstance(value, str):
                value = value.strip()
                if key not in SECONDS and value.endswith('%'):
                    value = value[:-1]
                elif key in SECONDS:
                    value = re.sub(r'\s*(seconds|sec|s)$', '', value, flags=re.I)
            elif key not in SECONDS and '%' in (cell.number_format or ''):
                value = float(value) * 100
            elif key in SECONDS and '%' in (cell.number_format or ''):
                raise ValueError
            value = float(value)
            if not math.isfinite(value) or value < 0 or (key not in SECONDS and value > 100):
                raise ValueError
        except (TypeError, ValueError):
            raise ValueError(f'Target row {i}: {label.value!r} needs a numeric value in the displayed unit.') from None
        out[key] = value
    missing = sorted(set(METRICS) - out.keys())
    if missing:
        raise ValueError('Target tab is missing: ' + ', '.join(METRICS[k][0] for k in missing) + '.')
    return out


def publish(con, workbook, through):
    # One small settings row in the existing status table, never a historical
    # number on a metric row. A missing tab records null, clearing old overrides.
    payload = json.dumps(workbook, separators=(',', ':'), allow_nan=False)
    con.run("""insert into kfg_pull_status(source,ran_at,ok,workbook_through,note)
                 values ('targets',now(),true,cast(:d as date),:payload)
                 on conflict (source) do update set ran_at=excluded.ran_at,ok=true,
                   workbook_through=excluded.workbook_through,note=excluded.note""",
            d=str(through), payload=payload)
