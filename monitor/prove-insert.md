# Proving the importers' insert path on a copy schema

`prove-insert` (`.github/workflows/prove-insert.yml`) runs the three batched
importers against a copy of the schema instead of his tables. Use it before an
upload that has to be relied on, or after a change to the writers.

## Building the copy (SQL editor, once per run)

```
drop schema if exists kfg_copy cascade;
create schema kfg_copy;
-- agents, daily_agent_metrics, daily_whatsapp_metrics, daily_queue_fte,
-- daily_brand_metrics, daily_agent_brand_metrics, daily_agent_workforce,
-- daily_op_metrics, kfg_pull_status, kfg_pull_log
create table kfg_copy.<t> (like public.<t> including all);      -- one per table above
insert into kfg_copy.<t> overriding system value select * from public.<t>;
-- then setval every identity sequence in kfg_copy to max(id)+1, or the first
-- insert collides with row 1
delete from kfg_copy.daily_whatsapp_metrics    where metric_date = '<day>';
delete from kfg_copy.daily_queue_fte           where metric_date = '<day>';
delete from kfg_copy.daily_brand_metrics       where metric_date = '<day>';
delete from kfg_copy.daily_agent_brand_metrics where metric_date = '<day>';
grant usage on schema kfg_copy to kfg_pull_writer;
grant select, insert, update, delete on all tables in schema kfg_copy to kfg_pull_writer;
grant usage, select, update on all sequences in schema kfg_copy to kfg_pull_writer;
```

The grant is not optional: without USAGE on the new schema every table reads
"does not exist" to `kfg_pull_writer`.

## Running it

Actions, `prove-insert`, Run workflow. It fetches the workbook from Drive, sets
`search_path` to the copy schema alone - so a table missing from the copy fails
instead of falling through to public - and runs `wa_import`, `fte_import` and
`import_brand`.

## What green means

1. The deleted day's rows exist again in the copy.
2. Their sums equal his table's for the same day.
3. Each importer's own gate passed, visible in `kfg_copy.kfg_pull_status`
   (`whatsapp`, `fte`, `action`): "gate ok: N cards match".

Then drop the copy: `drop schema kfg_copy cascade;`

## Result, 26 Dec 2026 (run 51880858264, green)

22 Dec removed from the copy, then created again: WhatsApp 10 rows (257/292/4,753.0
identical), FTE 6 (64.38/5.13), brand 5 (1,028/6,654.63/30.2360), agent-brand 133
against 172 in his table - the 39 difference are rows with NULL orders and NULL
sales, worth zero. Gates: 69, 6 and 232 cards match. His seven tables hashed the
same before and after.

It does not exercise the update path on a day that already exists with changed
figures; only a real upload with different numbers does that.
