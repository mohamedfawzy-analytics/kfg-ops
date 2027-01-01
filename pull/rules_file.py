"""His rules, read from the workbook he edits: the Rules tab inside his Raw Data
workbook when it carries one, and KFG-Rules.xlsx in the same Drive folder when it
does not.

His instruction, 1 January 2027: the rules belong in the month's own workbook,
because some of them change from month to month ("عايز اثبته جوه الرو داتا لان في
حاجات بتختلف من شهر للتاني فانا عايز اخلي الشهر محتواه كل حاجه"). So the pull
looks for a tab named Rules in the workbook it is importing, and reads the same
Rule / Item / Value rows there. A month whose workbook carries no such tab is read
from KFG-Rules.xlsx exactly as before, so nothing breaks before he adds it.

Nothing here substitutes a value. A rule neither place carries is reported by
name, and the caller decides: a page draws a dash, a pull stops and says so.
"""
import json, os, urllib.parse, urllib.request

NAME = 'KFG-Rules'
FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
TAB = 'Rules'
# the tab he is told to create, and the two spellings a rules workbook may carry
TABS = ('rules', 'kfg rules')
CACHE = None
SOURCE = None

RULES = ('brands', 'queues', 'client_hide', 'ob_minimum', 'ob_tabs', 'brand_tabs',
         'target_type', 'qa_attr', 'order_status', 'source_name', 'brand_labels', 'aht_cdm',
         'targets')


def _get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _download(path):
    """The newest KFG-Rules file in his Drive, the same way the raw workbook is
    fetched: by name, newest modified time wins, so a re-upload cannot hide.

    This is the fallback now: it is only fetched when the workbook the pull is
    importing carries no Rules tab of its own."""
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


def _rows(ws, limit=400):
    """The first rows of a sheet, in the shape the parser reads: the Rule, Item,
    Value and Detail columns, whatever else the sheet carries beside them."""
    out = []
    for row in ws.iter_rows(min_row=1, max_col=5, values_only=True):
        out.append(list(row))
        if len(out) >= limit:
            break
    return out


def _parse(rows, where):
    """Every rule the rows carry, in the shape the importers and the page use."""
    if not rows:
        return {}
    head = [str(c or '').strip().lower() for c in rows[0]]
    try:
        i_rule, i_item, i_val = head.index('rule'), head.index('item'), head.index('value')
    except ValueError:
        raise SystemExit('%s: the header row needs the columns Rule, Item and Value; '
                         'found %r' % (where, rows[0]))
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


def parse(path):
    """The rules in a workbook that is itself the rules file: its Rules tab when
    it has one, and its first sheet when it does not, as it has always been."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    for sheet in wb.worksheets:
        if str(sheet.title).strip().lower() in TABS:
            ws = sheet
            break
    if ws is None:
        ws = wb.worksheets[0]
    return _parse(_rows(ws), os.path.basename(path))


def tab_rules(path):
    """The rules in the Rules tab of a workbook, with that tab's own name, or None
    when the workbook carries no such tab.

    Only a tab he named Rules counts here. No other sheet of his workbook is ever
    read as if it were his rules: a tab called Master Sheet is his roster, and a
    pull that mistook it for rules would be worse than a pull with no rules."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        print('rules tab: %s could not be opened (%s); the rules file is used instead'
              % (os.path.basename(path), str(e)[:120]))
        return None
    try:
        for sheet in wb.worksheets:
            if str(sheet.title).strip().lower() in TABS:
                title = str(sheet.title).strip()
                where = 'the %s tab in %s' % (title, os.path.basename(path))
                return title, _parse(_rows(sheet), where)
        return None
    finally:
        try:
            wb.close()
        except Exception:
            pass


def load():
    """The rules in hand, read once per process, from the tab when his workbook
    has one and from the rules file when it does not."""
    global CACHE, SOURCE
    if CACHE is not None:
        return CACHE
    xl = os.environ.get('KFG_XL') or '/tmp/KFG.xlsx'
    got = tab_rules(xl) if os.path.exists(xl) else None
    if got is not None:
        title, rules = got
        CACHE = rules
        SOURCE = {'from': 'tab', 'sheet': title, 'workbook': os.path.basename(xl)}
        print('rules: read from the %s tab in %s' % (title, os.path.basename(xl)))
        return CACHE
    path = os.environ.get('KFG_RULES_XLSX') or '/tmp/KFG-Rules.xlsx'
    if not os.path.exists(path):
        _download(path)
    if not os.path.exists(path):
        CACHE = {}
        SOURCE = {'from': 'none'}
        print('rules: no %s tab in the workbook and no %s file; every rule is named, none is invented'
              % (TAB, NAME))
        return CACHE
    CACHE = parse(path)
    SOURCE = {'from': 'file', 'file': os.path.basename(path)}
    print('rules: read from %s' % os.path.basename(path))
    return CACHE


def source():
    """Where the rules in hand came from this run, for the page and the run log."""
    return dict(SOURCE) if SOURCE else {}


def source_line():
    """The same, as one sentence a person reads."""
    s = SOURCE or {}
    if s.get('from') == 'tab':
        return 'the %s tab in his workbook' % (s.get('sheet') or TAB)
    if s.get('from') == 'file':
        return s.get('file') or (NAME + '.xlsx')
    if s.get('from') == 'none':
        return 'neither a %s tab in his workbook nor %s.xlsx' % (TAB, NAME)
    return 'the %s tab in his workbook, or %s.xlsx when it carries none' % (TAB, NAME)


def reset():
    """Forget the rules in hand, so one process can read two workbooks."""
    global CACHE, SOURCE
    CACHE = None
    SOURCE = None


def missing(rules=None):
    """The rules the file does not carry, by name. Never a substitute value."""
    rules = load() if rules is None else rules
    return [k for k in RULES if not rules.get(k)]
