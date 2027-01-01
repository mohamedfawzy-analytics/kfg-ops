"""Edit KFG-Rules.xlsx in place, keeping the file he has open.

His rules file must stay one file with one identity: a link he was given has to
keep working. Drive's update call writes new bytes to the same file id, so the
row is changed under the same name and the same link.

What this run does is narrow and named: it drops a brand_labels row whose Item is
given on the command line. Nothing else in the file is touched.
"""
import io, json, os, sys, urllib.parse, urllib.request

import openpyxl

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
NAME = 'KFG-Rules'
DROP_RULE = sys.argv[1] if len(sys.argv) > 1 else 'brand_labels'
DROP_ITEM = sys.argv[2] if len(sys.argv) > 2 else 'SB'


def get(url, headers=None, data=None, method=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {}, data=data, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']
qs = urllib.parse.urlencode({'q': "name contains '%s' and trashed = false" % NAME,
                             'orderBy': 'modifiedTime desc', 'pageSize': '20',
                             'fields': 'files(id,name,modifiedTime)'})
files = [f for f in json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                                   {'Authorization': 'Bearer ' + tok})).get('files') or []
         if (f.get('name') or '').startswith(NAME)]
if not files:
    sys.exit('no %s file in Drive' % NAME)
f = sorted(files, key=lambda x: x.get('modifiedTime') or '', reverse=True)[0]
if len(files) > 1:
    print('warning: %d files match %s; the newest is used' % (len(files), NAME))
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'],
           {'Authorization': 'Bearer ' + tok})
wb = openpyxl.load_workbook(io.BytesIO(data))
ws = None
for sheet in wb.worksheets:
    if str(sheet.title).strip().lower() in ('rules', 'kfg rules'):
        ws = sheet
        break
ws = ws or wb.worksheets[0]
head = [str(c.value or '').strip().lower() for c in ws[1]]
i_rule, i_item = head.index('rule'), head.index('item')
gone = []
for r in range(ws.max_row, 1, -1):
    if (str(ws.cell(r, i_rule + 1).value or '').strip().lower() == DROP_RULE
            and str(ws.cell(r, i_item + 1).value or '').strip().upper() == DROP_ITEM.upper()):
        ws.delete_rows(r)
        gone.append(r)
if not gone:
    print('no %s row for %s; nothing to change, file left as it is' % (DROP_RULE, DROP_ITEM))
    sys.exit(0)
buf = io.BytesIO()
wb.save(buf)
body = buf.getvalue()
get('https://www.googleapis.com/upload/drive/v3/files/%s?uploadType=media' % f['id'],
    {'Authorization': 'Bearer ' + tok,
     'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'},
    data=body, method='PATCH')
print('edited %s in place: dropped %d %s row(s) for %s; %d rows left; file id unchanged (%s)'
      % (f.get('name'), len(gone), DROP_RULE, DROP_ITEM, ws.max_row - 1, f['id']))
