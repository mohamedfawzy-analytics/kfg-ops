"""Publish the figures the page paints, so a cold load during a pull can show them.

A pull rewrites the seven tables the page reads, so during a write there is no
safe way to read them: any row read then is from a mix of two workbooks. What
the page can legitimately show is the last finished run's figures, kept whole.

So the run that finishes last publishes them once, after its marker is ready:
one row per table, exactly the rows and the period the page itself would have
read. The page paints from that copy while a pull is writing, stamped as the
previous run's figures, and reads the live tables again the moment the marker
turns ready.

Nothing here is a second source of truth: the copy is only ever written from a
run that already passed every gate, and only ever read while publication is
pending.
"""
import json
import os
import sys

import gate

TABLES = ['daily_agent_metrics', 'daily_whatsapp_metrics', 'daily_queue_fte',
          'daily_brand_metrics', 'daily_agent_brand_metrics', 'daily_agent_workforce',
          'daily_op_metrics']

DDL = """
create table if not exists public.kfg_snapshot (
  source text primary key,
  built_at timestamptz not null default now(),
  run text,
  workbook_through date,
  payload jsonb not null
)
"""

# The page reads this with the signed-in session, so the table needs a read
# policy for authenticated accounts. It holds the same rows the page already
# reads from the live tables, so it adds no access a reader did not have.
POLICY = """
do $kfg$
begin
  execute 'alter table public.kfg_snapshot enable row level security';
  if not exists (select 1 from pg_policies
                  where schemaname = 'public' and tablename = 'kfg_snapshot'
                    and policyname = 'kfg_snapshot_read') then
    execute 'create policy kfg_snapshot_read on public.kfg_snapshot for select to authenticated using (true)';end
$kfg$
"""


def main():
    con = gate.connect()
    try:
        # The table is created once, by hand, in the project's SQL editor: the
        # pull's own role has no CREATE on schema public (42501), so it must not
        # try. It only reads and writes the rows.
        if not con.run("select to_regclass('public.kfg_snapshot') is not null")[0][0]:
            print('public.kfg_snapshot does not exist; nothing was published', file=sys.stderr)
            return 1
        row = con.run("select workbook_through::text from public.kfg_pull_status where source='dashboard-release'")
        through = str(row[0][0])[:10] if row and row[0][0] else None
        if not through:
            print('no verified period is published; the snapshot was not written')
            return 1
        first = through[:8] + '01'
        run = '%s:%s' % (os.environ.get('GITHUB_RUN_ID', ''), os.environ.get('GITHUB_RUN_ATTEMPT', ''))
        total = 0
        for table in TABLES:
            body = con.run(
                "select coalesce(json_agg(x order by x.id), '[]'::json)::text"
                " from (select * from public.%s where metric_date >= cast(:a as date)"
                " and metric_date <= cast(:b as date)) x" % table,
                a=first, b=through)[0][0]
            con.run("""insert into public.kfg_snapshot(source, built_at, run, workbook_through, payload)
                       values(:s, now(), :r, cast(:t as date), cast(:p as jsonb))
                       on conflict (source) do update set built_at = now(), run = :r,
                         workbook_through = cast(:t as date), payload = cast(:p as jsonb)""",
                    s=table, r=run, t=through, p=body)
            total += len(body)
            print('%s: %d bytes' % (table, len(body)))
        # The cards are not all drawn from those seven tables. The outbound card,
        # the quality tables and the AHT-by-brand card are drawn from the summary
        # row, and the targets come from the targets row, so the snapshot carries
        # both as well. Without them a page painted from the snapshot shows those
        # cards at zero, which is what happened on 1 January: a failed pull took
        # the outbound card to 0 while the last verified pull said 3,740.
        for source in ('page-summary', 'targets'):
            row = con.run("select note from public.kfg_pull_status where source = :s", s=source)
            note = row[0][0] if row and row[0][0] else None
            if not note:
                print('%s: no published row to keep; the page will say it has none' % source)
                continue
            try:
                payload = json.loads(note)
            except ValueError:
                print('%s: the published row is not readable; not kept' % source)
                continue
            con.run("""insert into public.kfg_snapshot(source, built_at, run, workbook_through, payload)
                       values(:s, now(), :r, cast(:t as date), cast(:p as jsonb))
                       on conflict (source) do update set built_at = now(), run = :r,
                         workbook_through = cast(:t as date), payload = cast(:p as jsonb)""",
                    s=source, r=run, t=through, p=json.dumps(payload))
            print('%s: kept' % source)
        print('snapshot published for %s through %s (%d bytes)' % (run, through, total))
        return 0
    finally:
        con.close()


if __name__ == '__main__':
    sys.exit(main())
