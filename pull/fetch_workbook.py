"""Fetch the KFG raw workbook from Drive for the scheduled pull.

The Google grant never leaves the Supabase project: this asks the kfg-pull
function for a one-hour access token, using the trigger key, and downloads
the newest KFG-Raw Data file with it.

Newest means newest by Drive's modifiedTime, whatever the name says. Drive
writes a " (1)" copy every time the same workbook is uploaded again, and that
copy is the newer file, so the plain name is never a tie-breaker: a file newer
by a minute wins even when its name carries a suffix. The name only has to
start with KFG-Raw Data, so a rename cannot silently stop the pull. The chosen
file, its id, its modified time and its size are printed and kept next to the
download, and the run summary carries the same line.
"""
import hashlib, json, os, re, sys, urllib.parse, urllib.request

FN = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull'
KEY = os.environ['KFG_TRIGGER_KEY']
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG.xlsx'


def get(url, headers=None, timeout=180):
    req = urllib.request.Request(url, headers=headers or {})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


tok = json.loads(get(FN + '?token=1', {'x-kfg-key': KEY}))['access_token']
PREFIX = 'KFG-Raw Data'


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


# Newest KFG-Raw Data file, suffix copies included: the copy Drive writes on a
# re-upload is the newer file, and the older one must never win by having the
# plainer name. The wider KFG-Raw lookup stays as a fallback so a rename cannot
# silently stop the pull; every run logs which file it read and why.
file_id = os.environ.get('KFG_PIN_FILE_ID', '')
want_sha = os.environ.get('KFG_PIN_SHA256', '')
if os.environ.get('KFG_REQUIRE_PIN') == '1' or file_id or want_sha:
    if not re.fullmatch(r'[A-Za-z0-9_-]{10,150}', file_id) or not re.fullmatch(r'[0-9a-f]{64}', want_sha):
        sys.exit('Pinned workbook identity is missing or invalid.')
    query = urllib.parse.urlencode({'fields': 'id,name,modifiedTime'})
    f = json.loads(get(f'https://www.googleapis.com/drive/v3/files/{file_id}?{query}',
                       {'Authorization': 'Bearer ' + tok}))
    if f.get('id') != file_id:
        sys.exit('Drive returned a different workbook identity.')
    how = 'fixed workbook for this run'
else:
    files = listing("name contains '%s' and trashed = false" % PREFIX)
    how = 'newest name containing KFG-Raw Data'
    if not files:
        files = listing("name contains 'KFG-Raw' and trashed = false")
        how = 'fallback: newest name containing KFG-Raw'
    if not files:
        sys.exit('no workbook named KFG-Raw found in Drive')
    f = pick(files)
print('drive lookup used %s' % how)
data = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % f['id'], {'Authorization': 'Bearer ' + tok})
digest = hashlib.sha256(data).hexdigest()
if want_sha and digest != want_sha:
    sys.exit('The workbook changed mid-run; no rows from a different revision will be imported.')
if os.environ.get('KFG_EMIT_PIN') == '1':
    if not re.fullmatch(r'[A-Za-z0-9_-]{10,150}', f['id']):
        sys.exit('Invalid workbook identity returned by Drive.')
    with open(os.environ['GITHUB_OUTPUT'], 'a', encoding='ascii') as output:
        output.write(f"file_id={f['id']}\nsha256={digest}\n")
with open(OUT, 'wb') as fh:
    fh.write(data)
line = 'workbook read: %s | id %s | modified %s | %d bytes' % (
    f['name'], f['id'], f.get('modifiedTime') or 'unknown', len(data))
print(line)
with open(OUT + '.source', 'w') as fh:
    fh.write(line + '\n')
summary = os.environ.get('GITHUB_STEP_SUMMARY')
if summary:
    with open(summary, 'a') as fh:
        fh.write(line + '\n')

# ---------------------------------------------------------------- his rules file
# The rules live in his hands, not in the code: in a tab named Rules inside the
# workbook fetched above when it carries one, and in KFG-Rules.xlsx in the same
# folder when it does not. Every job fetches the file for its own run anyway, the
# same way it fetches the workbook, so the fallback is always in hand and nothing
# is kept between steps. A file that is not there is said plainly; the importers
# then stop with the rule they need, rather than using a value of their own.
RULES_NAME = 'KFG-Rules'
RULES_OUT = '/tmp/KFG-Rules.xlsx'
try:
    rfiles = [f for f in listing("name contains '%s' and trashed = false" % RULES_NAME)
              if (f.get('name') or '').startswith(RULES_NAME)]
    if rfiles:
        rf = sorted(rfiles, key=lambda x: x.get('modifiedTime') or '', reverse=True)[0]
        rdata = get('https://www.googleapis.com/drive/v3/files/%s?alt=media' % rf['id'],
                    {'Authorization': 'Bearer ' + tok})
        with open(RULES_OUT, 'wb') as out:
            out.write(rdata)
        print('rules file: %s, modified %s, %d bytes' % (rf.get('name'), rf.get('modifiedTime'), len(rdata)))
    else:
        print('rules file: no %s file in Drive; the importers will name the rule they need' % RULES_NAME)
except Exception as e:
    print('rules file: could not be fetched (%s); the importers will name the rule they need' % str(e)[:120])
