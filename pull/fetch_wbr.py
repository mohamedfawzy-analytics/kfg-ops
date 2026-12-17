"""Fetch KFG_WBR_Data from Drive for the deck pull.

Same trigger key as the dashboard pull, different workbook: this asks the
kfg-pull function for a token and downloads the newest KFG_WBR file. It never
looks at KFG-Raw, so a deck refresh cannot pick the dashboard's workbook.
"""
import json, os, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/WBR.xlsx'


def get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']
EXACT = 'KFG_WBR_Data Till Dec.xlsx'


def listing(query):
    qs = urllib.parse.urlencode({
        'q': query,
        'orderBy': 'modifiedTime desc',
        'pageSize': '5',
        'fields': 'files(id,name,modifiedTime)',
    })
    return (json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                           {'Authorization': 'Bearer ' + tok})).get('files') or [])


files = listing("name = '%s' and trashed = false" % EXACT)
how = 'exact'
if not files:
    files = listing("name contains 'KFG_WBR' and trashed = false")
    how = 'fallback: newest name containing KFG_WBR'
if not files:
    sys.exit('no workbook named KFG_WBR found in Drive')
f = files[0]
print('drive lookup used %s' % how)
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
# the real Drive name travels with the file: the importer stores it in wbr_meta
with open(OUT + '.json', 'w', encoding='utf-8') as fh:
    json.dump({'name': f['name'], 'modified': f['modifiedTime'], 'bytes': len(data)}, fh)
print('downloaded %s %s %d bytes' % (f['name'], f['modifiedTime'], len(data)))
"""Fetch KFG_WBR_Data from Drive for the deck pull.

Same trigger key as the dashboard pull, different workbook: this asks the
kfg-pull function for a token and downloads the newest KFG_WBR file. It never
looks at KFG-Raw, so a deck refresh cannot pick the dashboard's workbook.
"""
import json, os, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/WBR.xlsx'


def get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']
EXACT = 'KFG_WBR_Data Till Dec.xlsx'


def listing(query):
    qs = urllib.parse.urlencode({
        'q': query,
        'orderBy': 'modifiedTime desc',
        'pageSize': '5',
        'fields': 'files(id,name,modifiedTime)',
    })
    return (json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                           {'Authorization': 'Bearer ' + tok})).get('files') or [])


files = listing("name = '%s' and trashed = false" % EXACT)
how = 'exact'
if not files:
    files = listing("name contains 'KFG_WBR' and trashed = false")
    how = 'fallback: newest name containing KFG_WBR'
if not files:
    sys.exit('no workbook named KFG_WBR found in Drive')
f = files[0]
print('drive lookup used %s' % how)
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
print('downloaded %s %s %d bytes' % (f['name'], f['modifiedTime'], len(data)))
