-- Apply as the existing workflow database owner before enabling new Actions.
-- This private schema is not a Supabase Data API schema.
begin;
create schema if not exists kfg_diagnostics;
revoke all on schema kfg_diagnostics from public, anon, authenticated, service_role;
create table if not exists kfg_diagnostics.run_details (
    run_id bigint not null,
    attempt integer not null,
    item text not null,
    saved_at timestamptz not null default now(),
    contents_gzip bytea not null check (octet_length(contents_gzip) <= 1048576),
    primary key (run_id, attempt, item)
);
alter table kfg_diagnostics.run_details enable row level security;
revoke all on table kfg_diagnostics.run_details from public, anon, authenticated, service_role;
commit;
