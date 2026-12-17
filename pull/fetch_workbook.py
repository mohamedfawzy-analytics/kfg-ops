"""Fetch the KFG raw workbook from Drive for the scheduled pull.

The Google grant never leaves the Supabase project: this asks the kfg-pull
function for a one-hour access token, using the trigger key, and downloads
the newest file named KFG-Raw with it.
"""
import json, os, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG.xlsx'


def get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']
EXACT = 'KFG-Raw Data-Dec 26.xlsx'


def listing(query):
    qs = urllib.parse.urlencode({
        'q': query,
        'orderBy': 'modifiedTime desc',
        'pageSize': '5',
        'fields': 'files(id,name,modifiedTime)',
    })
    return (json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                           {'Authorization': 'Bearer ' + tok})).get('files') or [])


# Exact name first, so a stray duplicate ("... (1).xlsx") can never win by being
# edited more recently. The contains lookup stays as a fallback so a rename of the
# intended workbook cannot silently stop the pull; every run logs which one it used.
files = listing("name = '%s' and trashed = false" % EXACT)
how = 'exact'
if not files:
    files = listing("name contains 'KFG-Raw' and trashed = false")
    how = 'fallback: newest name containing KFG-Raw'
if not files:
    sys.exit('no workbook named KFG-Raw found in Drive')
f = files[0]
print('drive lookup used %s' % how)
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
print('downloaded %s %s %d bytes' % (f['name'], f['modifiedTime'], len(data)))
