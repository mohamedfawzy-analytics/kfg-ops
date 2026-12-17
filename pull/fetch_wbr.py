"""Fetch KFG_WBR_Data.xlsx from Drive for the deck pull.

Same trigger key as the dashboard pull, different workbook: this asks the
kfg-pull function for a token and downloads KFG_WBR_Data.xlsx by its exact
name. It never looks at KFG-Raw, so a deck refresh cannot pick the dashboard's
workbook, and it no longer falls back to a fuzzy name match: if the file is not
there under that exact name the run fails instead of quietly building a deck
from whatever else looks close.
"""
import json, os, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/WBR.xlsx'
EXACT = 'KFG_WBR_Data.xlsx'
# optional pin, set only by a manual run that has to build from one named file
PINNED = (os.environ.get('KFG_WBR_FILE_ID') or '').strip()


def get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']


def listing(query):
    qs = urllib.parse.urlencode({
        'q': query,
        'orderBy': 'modifiedTime desc',
        'pageSize': '10',
        'fields': 'files(id,name,modifiedTime)',
    })
    return (json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                           {'Authorization': 'Bearer ' + tok})).get('files') or [])


if PINNED:
    f = json.loads(get('https://www.googleapis.com/drive/v3/files/%s?fields=id,name,modifiedTime' % PINNED,
                       {'Authorization': 'Bearer ' + tok}))
    print('drive lookup: pinned to file id %s (%s)' % (PINNED, f.get('name')))
else:
    files = listing("name = '%s' and trashed = false" % EXACT)
    if not files:
        sys.exit('no file named %s in Drive - refusing to build the deck from any other workbook' % EXACT)
    f = files[0]
    print('drive lookup: exact name %s -> %s' % (EXACT, f['id']))
    if len(files) > 1:
        print('note: %d files carry that exact name, using the newest modified one' % len(files))

data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
# the real Drive name travels with the file: the importer stores it in wbr_meta
with open(OUT + '.json', 'w', encoding='utf-8') as fh:
    json.dump({'name': f['name'], 'modified': f['modifiedTime'], 'bytes': len(data), 'id': f['id']}, fh)
print('downloaded %s %s %d bytes' % (f['name'], f['modifiedTime'], len(data)))
