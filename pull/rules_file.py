"""His rules, read from KFG-Rules.xlsx in his own Drive folder.

His instruction, 1 January: nothing that is data lives in the code. The brands,
the queues, which tabs are outbound and under which COMP_TYPEID, which tab holds
each brand's own figures, the smallest order a brand counts, the order status and
the source name are his to change. They live in one workbook he edits himself,
next to the raw workbook, and the pull reads them from there on every run.

Nothing here substitutes a value. A rule the file does not carry is reported by
name, and the caller decides: a page draws a dash, a pull stops and says so.
"""
import io, json, os, re, sys, urllib.parse, urllib.request

NAME = 'KFG-Rules'
FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
CACHE = None

RULES = ('brands', 'queues', 'client_hide', 'ob_minimum', 'ob_tabs', 'brand_tabs',
         'target_type', 'qa_attr', 'order_status', 'source_name', 'brand_labels', 'aht_cdm',
         'targets')


def _get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _download(path):
    """The newest KFG-Rules file in his Drive, the same way the raw workbook is
    fetched: by name, newest modified time wins, so a re-upload cannot hide."""
    key = os.environ.get('KFG_TRIGGER_KEY')
    if not key:
        return None
    tok = json.loads(_get(FN + '?token=1', {'x-kfg-key': key}))['access_token']
    qs = urllib.parse.urlencode({'q': "name contains '%s' and trashed = false" % NAME,
                                 'orderBy': 'modifiedTime desc', 'pageSize': '20',
                                 'fields': 'files(id,name,modifiedTime)'})
    files = json.loads(_get('https://www.googleapis.com/drive/v3/files?' + qs,
                            {'Authorization': 'Bearer ' + tok})).get('files') or []
    files = [f for f in files if (f.get('name') or '').startswith(NAME)]
    if not files:
        return None
    f = sorted(files, key=lambda x: x.get('modifiedTime') or '', reverse=True)[0]
    data = _get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'],
                {'Authorization': 'Bearer ' + tok})
    with open(path, 'wb') as out:
        out.write(data)
    print('rules file: %s, modified %s' % (f.get('name'), f.get('modifiedTime')))
    return path


def _split(value):
    return [p.strip() for p in str(value or '').split(',') if p.strip()]


def parse(path):
    """Every rule the file carries, in the shape the importers and the page use."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    for sheet in wb.worksheets:
        if str(sheet.title).strip().lower() in ('rules', 'kfg rules'):
            ws = sheet
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 400), max_col=5, values_only=True)]
    if not rows:
        return {}
    head = [str(c or '').strip().lower() for c in rows[0]]
    try:
        i_rule, i_item, i_val = head.index('rule'), head.index('item'), head.index('value')
    except ValueError:
        raise SystemExit('KFG-Rules.xlsx: the header row needs the columns Rule, Item and Value; '
                         'found %r' % (rows[0],))
    i_det = head.index('detail') if 'detail' in head else None
    out = {}
    for r in rows[1:]:
        if not r or len(r) <= i_rule:
            continue
        rule = str(r[i_rule] or '').strip().lower()
        if not rule:
            continue
        item = str(r[i_item] or '').strip() if len(r) > i_item else ''
        val = r[i_val] if len(r) > i_val else None
        det = r[i_det] if (i_det is not None and len(r) > i_det) else None
        if rule in ('brands', 'queues', 'client_hide'):
            got = _split(val)
            if got:
                out[rule] = got
        elif rule == 'ob_minimum':
            try:
                if item and val is not None and str(val).strip() != '':
                    out.setdefault('ob_minimum', {})[item.upper()] = float(val)
            except (TypeError, ValueError):
                pass
        elif rule == 'ob_tabs':
            try:
                comp = int(float(det))
            except (TypeError, ValueError):
                comp = None
            if item and str(val or '').strip():
                out.setdefault('ob_tabs', []).append([item.upper(), str(val).strip(), comp])
        elif rule == 'target':
            try:
                if item and str(val or '').strip() != '':
                    out.setdefault('targets', {})[item.strip().lower()] = float(val)
            except (TypeError, ValueError):
                pass
        elif rule == 'brand_labels':
            if item and str(val or '').strip():
                out.setdefault('brand_labels', {})[item.upper()] = str(val).strip()
        elif rule == 'aht_cdm':
            if str(val or '').strip():
                out['aht_cdm'] = str(val).strip()
        elif rule == 'brand_tabs':
            if item and str(val or '').strip():
                out.setdefault('brand_tabs', {})[item.upper()] = str(val)
        elif rule == 'target_type':
            if item and str(val or '').strip():
                out.setdefault('target_type', {})[item] = str(val).strip()
        elif rule == 'qa_attr':
            try:
                if item:
                    out.setdefault('qa_attr', {})[item] = int(float(val))
            except (TypeError, ValueError):
                pass
        elif rule in ('order_status', 'source_name'):
            if str(val or '').strip():
                out[rule] = str(val).strip()
    return out


def load():
    """The rules in hand, read once per process."""
    global CACHE
    if CACHE is not None:
        return CACHE
    path = os.environ.get('KFG_RULES_XLSX') or '/tmp/KFG-Rules.xlsx'
    if not os.path.exists(path):
        _download(path)
    if not os.path.exists(path):
        CACHE = {}
        return CACHE
    CACHE = parse(path)
    return CACHE


def missing(rules=None):
    """The rules the file does not carry, by name. Never a substitute value."""
    rules = load() if rules is None else rules
    return [k for k in RULES if not rules.get(k)]
