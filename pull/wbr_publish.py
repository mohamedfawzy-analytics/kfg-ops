"""Publish the built deck into public.wbr_deck, behind the deck's own access list.

The deck is not a file in the public repo any more. It lives in one row of
public.wbr_deck, a table whose only read policy is public.deck_allowed(): the
signed-in account has to be an active app account whose email is on
public.wbr_deck_access. Anyone else - signed in or not - is refused the bytes by
the database, not by a hidden button.

The table and its policy are created once, by the project owner, in
db/wbr_deck.sql; this script only writes the row, using the credentials the deck
workflow already has.

Usage: python wbr_publish.py /tmp/deck_a.html [workbook name]
"""
import hashlib
import json
import os
import sys

import pg8000.native

HTML = sys.argv[1] if len(sys.argv) > 1 else '/tmp/deck_a.html'

# What this deck was built from: the real Drive name and the time that file was
# last changed, taken from the record the fetch writes next to the workbook.
XL = os.environ.get('KFG_XL', '/tmp/WBR.xlsx')
SRC = {}
try:
    with open(XL + '.json', encoding='utf-8') as _fh:
        SRC = json.load(_fh)
except Exception:
    SRC = {}


def workbook_label():
    if len(sys.argv) > 2 and sys.argv[2].strip():
        return sys.argv[2].strip()
    if SRC.get('name'):
        return '%s | modified %s' % (SRC['name'], SRC.get('modified') or 'unknown')
    return 'unknown (the fetch left no record next to %s)' % XL


WORKBOOK = workbook_label()

raw = open(HTML, 'rb').read()
html = raw.decode('utf-8')
md5 = hashlib.md5(raw).hexdigest()

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

try:
    have = db.run("select md5 from public.wbr_deck where id = 1")
except Exception as exc:                                   # noqa: BLE001
    sys.exit('public.wbr_deck is not there yet (%s) - run db/wbr_deck.sql once' % exc)

if have and have[0][0] == md5:
    # Same deck, but the record of what it was built from still has to be right:
    # a stale workbook name is what misled us before, so it is corrected even
    # when the deck itself does not change.
    db.run("""update public.wbr_deck set workbook = :w where id = 1 and workbook is distinct from :w""",
           w=WORKBOOK)
    print('the published deck is already this build (%s) - the workbook record was set to %s' % (md5, WORKBOOK))
else:
    db.run("""insert into public.wbr_deck (id, html, md5, bytes, workbook, built_at)
              values (1, :h, :m, :b, :w, now())
              on conflict (id) do update set html = excluded.html, md5 = excluded.md5,
                bytes = excluded.bytes, workbook = excluded.workbook, built_at = now()""",
           h=html, m=md5, b=len(raw), w=WORKBOOK)
    print('published %d bytes, md5 %s' % (len(raw), md5))
print('workbook recorded: %s' % WORKBOOK)
