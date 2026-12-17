"""Publish the built deck into the database, behind the deck's own access list.

The deck is not a file in the public repo any more. This writes the built HTML
into public.wbr_deck, a table only signed-in accounts on public.wbr_deck_access
can read, so a person who was not deliberately given the deck cannot fetch its
bytes at all - not just miss the button.

It runs from the deck workflow, which already holds the database credentials, so
the deck has no new secret of its own.

Usage: python wbr_publish.py /tmp/deck_a.html [workbook name]
"""
import hashlib
import json
import os
import sys

import pg8000.native

HTML = sys.argv[1] if len(sys.argv) > 1 else '/tmp/deck_a.html'
WORKBOOK = sys.argv[2] if len(sys.argv) > 2 else 'KFG_WBR_Data.xlsx'

raw = open(HTML, 'rb').read()
html = raw.decode('utf-8')
md5 = hashlib.md5(raw).hexdigest()

DDL = [
    """create table if not exists public.wbr_deck (
         id int primary key,
         html text not null,
         md5 text not null,
         bytes int not null,
         workbook text,
         built_at timestamptz not null default now()
       )""",
    # who may open the deck: one row per account, added by him
    """create table if not exists public.wbr_deck_access (
         email text primary key,
         note text,
         added_at timestamptz not null default now()
       )""",
    "alter table public.wbr_deck enable row level security",
    "alter table public.wbr_deck_access enable row level security",
    "revoke all on public.wbr_deck from anon, authenticated",
    "revoke all on public.wbr_deck_access from anon, authenticated",
    "grant select on public.wbr_deck to authenticated",
    "drop policy if exists wbr_deck_read on public.wbr_deck",
    # the only way in: the signed-in account's email is on the access list
    """create policy wbr_deck_read on public.wbr_deck for select to authenticated
       using (exists (select 1 from public.wbr_deck_access a
                      where lower(a.email) = lower(coalesce(auth.jwt() ->> 'email', ''))))""",
    # admins and owners of the app start with the deck; anyone else he adds himself
    """insert into public.wbr_deck_access (email, note)
       select lower(u.email), 'seeded from the app admin role'
         from public.app_users u
        where u.email is not null and u.role in ('admin', 'owner')
       on conflict (email) do nothing""",
    "notify pgrst, 'reload schema'",
]

db = pg8000.native.Connection(
    user=os.environ['KFG_DB_USER'], password=os.environ['KFG_DB_PASSWORD'],
    host=os.environ['KFG_DB_HOST'], database='postgres', port=5432)

for stmt in DDL:
    db.run(stmt)

have = db.run("select md5 from public.wbr_deck where id = 1")
if have and have[0][0] == md5:
    print('the published deck is already this build (%s) - nothing written' % md5)
else:
    db.run("""insert into public.wbr_deck (id, html, md5, bytes, workbook, built_at)
              values (1, :h, :m, :b, :w, now())
              on conflict (id) do update set html = excluded.html, md5 = excluded.md5,
                bytes = excluded.bytes, workbook = excluded.workbook, built_at = now()""",
           h=html, m=md5, b=len(raw), w=WORKBOOK)
    print('published %d bytes, md5 %s' % (len(raw), md5))

rows = db.run("select email from public.wbr_deck_access order by email")
print('accounts allowed to open the deck: %s' % ', '.join(r[0] for r in rows))
