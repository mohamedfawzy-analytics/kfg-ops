"""Fetch the WBR workbook from Drive for the deck pull.

Same trigger key as the dashboard pull, different workbook: this asks the
kfg-pull function for a token and downloads the newest KFG_WBR_Data file.

Newest means newest by Drive's modifiedTime, whatever the name says. Drive
writes a " (1)" copy every time the same workbook is uploaded again, and that
copy is the newer file, so the plain name is never a tie-breaker: a file newer
by a minute wins even when its name carries a suffix. The name only has to
contain KFG_WBR_Data, and it never looks at KFG-Raw, so a deck refresh cannot
pick the dashboard's workbook.

The chosen file, its id, its modified time and its size are printed and kept
next to the download, and the run summary carries the same line.
"""
import json, os, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/WBR.xlsx'
PREFIX = 'KFG_WBR_Data'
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
        'pageSize': '20',
        'fields': 'files(id,name,modifiedTime)',
    })
    return (json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                           {'Authorization': 'Bearer ' + tok})).get('files') or [])


def pick(files):
    """The newest file wins, whatever its name. A file with no modified time
    sorts last, so an unreadable timestamp can never beat a real one."""
    return sorted(files, key=lambda f: f.get('modifiedTime') or '', reverse=True)[0]


if PINNED:
    f = json.loads(get('https://www.googleapis.com/drive/v3/files/%s?fields=id,name,modifiedTime' % PINNED,
                       {'Authorization': 'Bearer ' + tok}))
    print('drive lookup: pinned to file id %s (%s)' % (PINNED, f.get('name')))
else:
    files = listing("name contains '%s' and trashed = false" % PREFIX)
    if not files:
        sys.exit('no file named %s in Drive - refusing to build the deck from any other workbook' % PREFIX)
    f = pick(files)
    print('drive lookup: newest name containing %s -> %s' % (PREFIX, f['id']))
    if len(files) > 1:
        print('note: %d files carry that name, using the newest modified one (%s)' % (len(files), f['name']))

data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
# the real Drive name travels with the file: the importer stores it in wbr_meta
with open(OUT + '.json', 'w', encoding='utf-8') as fh:
    json.dump({'name': f['name'], 'modified': f['modifiedTime'], 'bytes': len(data), 'id': f['id']}, fh)
line = 'deck workbook read: %s | id %s | modified %s | %d bytes' % (
    f['name'], f['id'], f.get('modifiedTime') or 'unknown', len(data))
print(line)
with open(OUT + '.source', 'w') as fh:
    fh.write(line + '\n')
summary = os.environ.get('GITHUB_STEP_SUMMARY')
if summary:
    with open(summary, 'a') as fh:
        fh.write(line + '\n')
