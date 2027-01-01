import tabname

tabname.install()
"""Dashboard thresholds from the optional Metric | Target tab.

These are status thresholds only. The date-and-brand AOV inputs remain in GCA
Target, and the separate WBR workbook keeps owning its presentation targets.
"""
import json
import math
import re
import rules as rulebook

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

# The rules the importers used to carry as Python literals. A row whose label
# starts with one of these is read as a rule, not as a card target, so he can
# change a brand list or a minimum order without anyone editing the code.
RULE_BRANDS = ('brands', 'brand list', 'brand order')
RULE_OB_MIN = ('ob minimum', 'ob min', 'minimum order', 'ob minimum order')
RULE_QA_ATTR = ('qa nc attribute', 'nc attribute', 'quality attribute count')
RULE_OB_TAB = ('ob tab', 'outbound tab')
RULE_STATUS = ('order status', 'orderstatus', 'closed status')
RULE_SOURCE = ('source name', 'src name', 'call source')
RULE_BRAND_TAB = ('brand tab', 'brand sheet', 'brand detail tab')
RULE_QUEUES = ('queues', 'queue list', 'quality queues')
RULE_TARGET_TYPE = ('target type',)


RULE_PREFIXES = {'brands': RULE_BRANDS, 'ob_min': RULE_OB_MIN, 'qa_attr': RULE_QA_ATTR,
                 'ob_tab': RULE_OB_TAB, 'brand_tab': RULE_BRAND_TAB,
                 'target_type': RULE_TARGET_TYPE}


def _rule_name(kind, label):
    """What the row is about: the words he wrote after the rule's own name.

    "QA NC Attribute IB AR" is about "IB AR", not about "AR"; "Target type OB
    Sales" is about "OB Sales". Taking the last word loses every name that is
    two words long, so the prefix is measured and removed instead."""
    prefixes = RULE_PREFIXES.get(kind) or ()
    words = str(label or '').split()
    low = [w.casefold() for w in words]
    best = 0
    for pre in prefixes:
        pw = pre.split()
        if low[:len(pw)] == pw and len(pw) > best:
            best = len(pw)
    return ' '.join(words[best:]).strip() if best else ''


def _rule_kind(label_key):
    for pre in RULE_BRANDS:
        if label_key == pre:
            return 'brands'
    for pre in RULE_OB_MIN:
        if label_key.startswith(pre + ' '):
            return 'ob_min'
    for pre in RULE_QA_ATTR:
        if label_key.startswith(pre + ' '):
            return 'qa_attr'
    for pre in RULE_OB_TAB:
        if label_key.startswith(pre + ' '):
            return 'ob_tab'
    if label_key in RULE_STATUS:
        return 'order_status'
    if label_key in RULE_SOURCE:
        return 'source_name'
    for pre in RULE_BRAND_TAB:
        if label_key.startswith(pre + ' '):
            return 'brand_tab'
    if label_key in RULE_QUEUES:
        return 'queues'
    for pre in RULE_TARGET_TYPE:
        if label_key.startswith(pre + ' '):
            return 'target_type'
    return None


def _rule_value(kind, label_key, value):
    """A rule row as the sheet spells it: a brand list, a number, or a tab and
    its COMP_TYPEID."""
    if kind == 'brands':
        parts = [p.strip() for p in str(value or '').replace(';', ',').split(',')]
        return [p for p in parts if p]
    if kind == 'ob_min':
        return float(str(value).strip().rstrip('%'))
    if kind == 'qa_attr':
        return int(round(float(str(value).strip())))
    if kind in ('order_status', 'source_name'):
        text = str(value or '').strip()
        if not text:
            raise ValueError('needs a value')
        return text
    if kind == 'queues':
        parts = [p.strip() for p in str(value or '').replace(';', ',').split(',')]
        return [p for p in parts if p]
    if kind == 'target_type':
        text = str(value or '').strip()
        if not text:
            raise ValueError('needs a target type, like "Target type WhatsApp" and "manual program level"')
        if '|' in text:
            text = text.split('|', 1)[1].strip()
        return text
    if kind == 'brand_tab':
        text = str(value or '').strip()
        if not text:
            raise ValueError('needs the workbook tab, like "Brand tab PH" and "Pizza Hut"')
        if '|' in text:
            text = text.split('|', 1)[1].strip()
        return text
    if kind == 'ob_tab':
        text = str(value or '').strip()
        if '|' in text:
            tab, comp = text.split('|', 1)
        else:
            bits = text.rsplit(None, 1)
            if len(bits) != 2:
                raise ValueError('needs a tab and a COMP_TYPEID, like "PH OB|190"')
            tab, comp = bits
        return [tab.strip(), int(str(comp).strip())]
    return None

# There are no approved thresholds in the code. A card his Targets tab does not
# name has no target, and the page says so: a figure nobody gave is not a figure.
# Which cards those are is published with the targets, so the page can name them.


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
        raise ValueError('Target header on row 1 needs one Metric and one Target column.')
    mi, ti = headers.index('metric'), headers.index('target')
    aliases = {label: key for key, spellings in METRICS.items() for label in spellings}
    out = {}
    rules = {}
    seen = set()
    tab_rules = set()
    for i, row in enumerate(rows, 2):
        label_cell, value_cell = row[mi], row[ti]
        label = str(label_cell.value or '').strip()
        if not label and value_cell.value is None:
            continue
        label_key = norm(label)
        if not label_key:
            raise ValueError(f'Target row {i}: missing metric name.')
        kind = _rule_kind(label_key)
        if kind:
            if label_key in seen:
                raise ValueError(f'Target row {i}: duplicate rule {label!r}.')
            seen.add(label_key)
            tab_rules.add(kind)
            try:
                got = _rule_value(kind, label_key, value_cell.value)
            except (TypeError, ValueError) as e:
                raise ValueError(f'Target row {i}: {label!r} {e}') from None
            name = _rule_name(kind, label)
            if kind == 'brands':
                rules['brands'] = got
            elif kind == 'ob_min':
                rules.setdefault('ob_minimum', {})[name.upper()] = got
            elif kind == 'qa_attr':
                # his sheet writes the queue after the IB house name: "IB" is the
                # Arabic inbound queue, "IB WhatsApp" is WhatsApp, "IB OB Sales" is
                # OB Sales. The page and the readers know the queue names, so the
                # house prefix comes off here and nowhere else.
                qn = ' '.join(str(name).split())
                if qn.upper() == 'IB':
                    qn = 'IB AR'
                elif qn.upper().startswith('IB '):
                    qn = qn[3:].strip()
                rules.setdefault('qa_attr', {})[qn] = got
            elif kind == 'ob_tab':
                rules.setdefault('ob_tabs', []).append([name.upper(), got[0], got[1]])
            elif kind in ('order_status', 'source_name'):
                rules[kind] = got
            elif kind == 'brand_tab':
                rules.setdefault('brand_tabs', {})[name.upper()] = got
            elif kind == 'queues':
                rules['queues'] = got
            elif kind == 'target_type':
                rules.setdefault('target_type', {})[name] = got
            continue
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
    # Every rule the pull uses is published, not only the ones his tab happened to
    # name: the page reads its brand list, its queue list and the quality block
    # labels from here, so it carries no list of its own. from_tab says which of
    # them his tab actually named, so a value that is still the approved default is
    # never mistaken for his.
    if tab_rules:
        print('the Targets tab also carries %s; his rules (from %s) are what count'
              % (', '.join(sorted(tab_rules)), rulebook.source_line()))
    # The rules live in his own workbook, not in the code and not in this tab: the
    # Rules tab of the workbook being imported when it has one, KFG-Rules.xlsx when
    # it does not. They are published with the targets so the page reads its brand
    # list, its queue list and the quality labels from there.
    try:
        eff = dict(rulebook.from_workbook(None) or {})
        src = rulebook.source()
    except SystemExit:
        eff = {}
        src = {}
    eff['from_file'] = sorted(eff.keys())
    eff['_from'] = src.get('from')
    eff['_source'] = rulebook.source_line()
    out['_rules'] = eff
    # A target his rules file carries is his too, dated there in his own file. It
    # fills a card his Targets tab leaves blank, so a value he approved is never
    # lost and never has to live in the code.
    from_rules = (eff.get('targets') or {})
    for key, value in from_rules.items():
        if key in METRICS and key not in out:
            try:
                v = float(value)
            except (TypeError, ValueError):
                continue
            if math.isfinite(v) and v >= 0:
                out[key] = v
    absent = sorted(set(METRICS) - set(k for k in out if k != '_rules'))
    out['_missing'] = absent
    if absent:
        print('His Targets tab carries no target for %d card(s): %s' % (
            len(absent), ', '.join(METRICS[k][0] for k in absent)))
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
