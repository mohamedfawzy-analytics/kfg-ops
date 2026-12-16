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
qs = urllib.parse.urlencode({
    'q': "name contains 'KFG-Raw' and trashed = false",
    'orderBy': 'modifiedTime desc',
    'pageSize': '5',
    'fields': 'files(id,name,modifiedTime)',
})
lst = json.loads(get('https://www.googleapis.com/drive/v3/files?' + qs,
                     {'Authorization': 'Bearer ' + tok}))
files = lst.get('files') or []
if not files:
    sys.exit('no workbook named KFG-Raw found in Drive')
f = files[0]
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
with open(OUT, 'wb') as fh:
    fh.write(data)
print('downloaded %s %s %d bytes' % (f['name'], f['modifiedTime'], len(data)))
