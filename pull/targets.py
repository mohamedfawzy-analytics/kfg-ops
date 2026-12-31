"""Dashboard thresholds from the optional Metric | Target tab.

These are status thresholds only. The date-and-brand AOV inputs remain in GCA
Target, and the separate WBR workbook keeps owning its presentation targets.
"""
import json
import math
import re

TAB_NAMES = {'target', 'targets', 'تارجت'}
# Every spelling a person might type for each card. He writes the tab himself, so
# the label is read as a person means it, not as a column name: the trailing unit
# is dropped before matching (see norm) and the everyday names are all here.
METRICS = {
    'aht': ('aht', 'aht by brand', 'average handling time', 'avg handling time',
            'average handling time by brand', 'handle time'),
    'gca': ('gca', 'gca by brand', 'gca score'),
    'fte': ('fte', 'fte % by queue', 'fte by queue', 'fte per queue', 'fte percentage',
            'queue fte', 'fte by queue %'),
    'hold': ('hold', 'hold %', 'hold rate', 'hold percentage'),
    'adherence': ('adherence', 'adherence %', 'adherence rate', 'adherence percentage'),
    'conformance': ('conformance', 'conformance %', 'conformance rate', 'conformance percentage'),
    'absenteeism': ('absenteeism', 'absence rate', 'absenteeism %', 'absence %', 'absence'),
    'wa_reply': ('avg responded per reply', 'whatsapp avg responded per reply', 'whatsapp reply',
                 'whatsapp average reply', 'whatsapp avg reply', 'average reply',
                 'responded per reply', 'whatsapp responded per reply'),
    'wa_first': ('avg first respond', 'whatsapp avg first respond', 'whatsapp first response',
                 'whatsapp first reply', 'whatsapp avg first response', 'first response',
                 'first reply', 'avg first response'),
}
SECONDS = {'aht', 'wa_reply', 'wa_first'}

# The approved thresholds the page has always used. A tab that names only some of
# the cards is a person setting the ones he cares about, not a broken tab: the
# rest keep exactly these values, so nothing on a card moves because a row is
# absent. Kept identical to DEFAULT_TARGETS in app.html on purpose.
DEFAULT_TARGETS = {'aht': 150, 'gca': 100, 'fte': 99, 'hold': 3, 'adherence': 95,
                   'conformance': 99, 'absenteeism': 5, 'wa_reply': 100, 'wa_first': 30}


def norm(value):
    """The label as a person means it: case, spacing and a trailing unit do not
    change which card it names. "FTE %", "FTE%", "fte ( % )" and "FTE" are one."""
    text = ' '.join(str(value or '').strip().casefold().split())
    text = re.sub(r'\s*\((sec|secs|seconds|second|%|percent)\)\s*$', '', text)
    text = re.sub(r'\s*(%|percent)$', '', text)
    text = re.sub(r'\s*\((sec|secs|seconds|second)\)\s*$', '', text)
    return text.strip(' .:-\u2013')


def read(wb):
    names = [n for n in wb.sheetnames if norm(n) in TAB_NAMES]
    if not names:
        return None
    if len(names) != 1:
        raise ValueError('Keep exactly one dashboard target tab (Target / Targets / تارجت).')
    rows = wb[names[0]].iter_rows()
    headers = [norm(c.value) for c in next(rows, [])]
    if headers.count('metric') != 1 or headers.count('target') != 1:
        print('Target tab could not be read: row 1 needs one Metric and one Target header; using approved defaults.')
        out = dict(DEFAULT_TARGETS)
        return out
    mi, ti = headers.index('metric'), headers.index('target')
    aliases = {label: key for key, spellings in METRICS.items() for label in spellings}
    out = {}
    seen = set()
    skipped = []
    for i, row in enumerate(rows, 2):
        label_cell, value_cell = row[mi], row[ti]
        label = str(label_cell.value or '').strip()

These are status thresholds only. The date-and-brand AOV inputs remain in GCA
Target, and the separate WBR workbook keeps owning its presentation targets.
"""
import json
import math
import re

TAB_NAMES = {'target', 'targets', 'تارجت'}
# Every spelling a person might type for each card. He writes the tab himself, so
# the label is read as a person means it, not as a column name: the trailing unit
# is dropped before matching (see norm) and the everyday names are all here.
METRICS = {
    'aht': ('aht', 'aht by brand', 'average handling time', 'avg handling time',
            'average handling time by brand', 'handle time'),
    'gca': ('gca', 'gca by brand', 'gca score'),
    'fte': ('fte', 'fte % by queue', 'fte by queue', 'fte per queue', 'fte percentage',
            'queue fte', 'fte by queue %'),
    'hold': ('hold', 'hold %', 'hold rate', 'hold percentage'),
    'adherence': ('adherence', 'adherence %', 'adherence rate', 'adherence percentage'),
    'conformance': ('conformance', 'conformance %', 'conformance rate', 'conformance percentage'),
    'absenteeism': ('absenteeism', 'absence rate', 'absenteeism %', 'absence %', 'absence'),
    'wa_reply': ('avg responded per reply', 'whatsapp avg responded per reply', 'whatsapp reply',
                 'whatsapp average reply', 'whatsapp avg reply', 'average reply',
                 'responded per reply', 'whatsapp responded per reply'),
    'wa_first': ('avg first respond', 'whatsapp avg first respond', 'whatsapp first response',
                 'whatsapp first reply', 'whatsapp avg first response', 'first response',
                 'first reply', 'avg first response'),
}
SECONDS = {'aht', 'wa_reply', 'wa_first'}

# The approved thresholds the page has always used. A tab that names only some of
# the cards is a person setting the ones he cares about, not a broken tab: the
# rest keep exactly these values, so nothing on a card moves because a row is
# absent. Kept identical to DEFAULT_TARGETS in app.html on purpose.
DEFAULT_TARGETS = {'aht': 150, 'gca': 100, 'fte': 99, 'hold': 3, 'adherence': 95,
                   'conformance': 99, 'absenteeism': 5, 'wa_reply': 100, 'wa_first': 30}


def norm(value):
    """The label as a person means it: case, spacing and a trailing unit do not
    change which card it names. "FTE %", "FTE%", "fte ( % )" and "FTE" are one."""
    text = ' '.join(str(value or '').strip().casefold().split())
    text = re.sub(r'\s*\((sec|secs|seconds|second|%|percent)\)\s*$', '', text)
    text = re.sub(r'\s*(%|percent)$', '', text)
    text = re.sub(r'\s*\((sec|secs|seconds|second)\)\s*$', '', text)
    return text.strip(' .:-\u2013')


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
    aliases = {label: key for key, spellings in METRICS.items() for label in spellings}
    out = {}
    seen = set()
    for i, row in enumerate(rows, 2):
        label_cell, value_cell = row[mi], row[ti]
        label = str(label_cell.value or '').strip()
        if not label and value_cell.value is None:
            continue
        label_key = norm(label)
        if not label_key:
            raise ValueError(f'Target row {i}: missing metric name.')
        key = aliases.get(label_key, label)
        duplicate_key = aliases.get(label_key, label_key)
        if duplicate_key in seen:
            raise ValueError(f'Target row {i}: duplicate metric {label!r}.')
        value = value_cell.value
        try:
            if isinstance(value, bool) or value is None:
                raise ValueError
            if isinstance(value, str):
                value = value.strip()
                if key not in SECONDS and value.endswith('%'):
                    value = value[:-1]
                elif key in SECONDS:
                    value = re.sub(r'\s*(seconds|sec|s)$', '', value, flags=re.I)
            elif key in METRICS and key not in SECONDS and '%' in (value_cell.number_format or ''):
                value = float(value) * 100
            elif key in SECONDS and '%' in (value_cell.number_format or ''):
                raise ValueError
            value = float(value)
            if not math.isfinite(value) or value < 0:
                raise ValueError
            if key in METRICS and key not in SECONDS and value > 100:
                raise ValueError
        except (TypeError, ValueError):
            raise ValueError(f'Target row {i}: {label!r} needs a numeric value in the displayed unit.') from None
        out[key] = value
        seen.add(duplicate_key)
    missing = sorted(set(METRICS) - out.keys())
    for key in missing:
        out[key] = DEFAULT_TARGETS[key]
    if missing:
        print('Target tab leaves %d card(s) on the approved defaults: %s' % (
            len(missing), ', '.join('%s %s' % (METRICS[k][0], DEFAULT_TARGETS[k]) for k in missing)))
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
