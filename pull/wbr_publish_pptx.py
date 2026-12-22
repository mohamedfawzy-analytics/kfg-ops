"""Publish the deck's PowerPoint file next to the deck, behind the same access list.

The deck lives in public.wbr_deck as row id = 1 (the HTML). The PowerPoint file
is row id = 2 of the same table: same read policy (public.deck_allowed()), same
"only an account on the deck's access list can read a byte of it" rule, no new
table and no schema change. The file itself is stored base64 in the html column
because that column is already the table's payload column; md5, bytes, workbook
and built_at say what it is.

Usage: python wbr_publish_pptx.py /tmp/KFG_WBR.pptx
"""
import base64
import hashlib
import json
import os
import sys

import pg8000.native

PPTX = sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG_WBR.pptx'

# What this deck was built from, recorded with the file: the fetch writes the
# real Drive name, id, modified time and size next to the workbook it downloaded.
# The old default here said "KFG WBR.pptx", a name that is not the source at all,
# and a stale record misled everyone reading it.
XL = os.environ.get('KFG_XL', '/tmp/WBR.xlsx')
SRC = {}
try:
    with open(XL + '.json', encoding='utf-8') as _fh:
        SRC = json.load(_fh)
except Exception:
    SRC = {}


def workbook_label():
    """The file it actually read, with the time it was last changed."""
    if len(sys.argv) > 2 and sys.argv[2].strip():
        return sys.argv[2].strip()
    if SRC.get('name'):
        return '%s | modified %s' % (SRC['name'], SRC.get('modified') or 'unknown')
    return 'unknown (the fetch left no record next to %s)' % XL


WORKBOOK = workbook_label()

raw = open(PPTX, 'rb').read()
md5 = hashlib.md5(raw).hexdigest()
b64 = base64.b64encode(raw).decode('ascii')

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

try:
    have = db.run("select md5 from public.wbr_deck where id = 2")
except Exception as exc:                                   # noqa: BLE001
    sys.exit('public.wbr_deck is not there yet (%s) - run db/wbr_deck.sql once' % exc)

if have and have[0][0] == md5:
    print('the published PowerPoint is already this build (%s) - nothing written' % md5)
else:
    db.run("""insert into public.wbr_deck (id, html, md5, bytes, workbook, built_at)
              values (2, :h, :m, :b, :w, now())
              on conflict (id) do update set html = excluded.html, md5 = excluded.md5,
                bytes = excluded.bytes, workbook = excluded.workbook, built_at = now()""",
           h=b64, m=md5, b=len(raw), w=WORKBOOK)
    print('published %d bytes, md5 %s' % (len(raw), md5))
print('workbook recorded: %s' % WORKBOOK)
