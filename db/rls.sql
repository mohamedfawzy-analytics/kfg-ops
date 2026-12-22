-- Each account reads only the people it was given.
--
-- DO NOT RUN THIS FILE AS WRITTEN. Read the note below first.
--
-- His requirement: "each person sees only what he assigns". The page hides other
-- people's numbers in the browser, which protects nothing on its own, so the rule
-- belongs in the database. That part is already true: the project has app_role()
-- and visible_agent_ids() and a read policy on every table, and every real role is
-- scoped. What is missing is the second half below.
--
-- The trap, found before this file was applied: the Project tab does not read
-- project totals. It builds them from the person-level tables, the same
-- daily_agent_metrics rows the per-person policy scopes. Scope that table per
-- person and a team leader's Project tab becomes their own team's totals, and an
-- account with no people sees zeros. So the two halves have to move together:
--
--   1. give the Project tab its own source, a view that returns only aggregates
--      (date, offered, answered, talk, calls, hold, short calls, WhatsApp totals,
--      adherence, conformance) and no person's identity, readable by every
--      signed-in account; and point the page's Project cards at it; then
--   2. scope the person-level tables, which is what the rest of this file does.
--
-- Step 1 is a page change, not only SQL: compute(), the daily panels and the
-- sparklines all read the person rows today. Until that change is made and
-- checked, applying the person-level policies would silently shrink the Project
-- tab for everyone who is not an admin.
--
-- Who sees what, once both halves are in:
--   admin -> every agent, and the project view
--   am    -> the agents under that account manager, and the project view
--   tl    -> that team leader and their agents, and the project view
--   agent -> that agent alone, and the project view
--   visitor -> no personal rows; the project view only, which is what the demo
--              account should show and does not today
--
-- Applied once to the kfg-ops project by its owner (Supabase SQL editor).
-- Re-running replaces each policy; nothing is dropped that holds data.
--
-- Before running, confirm the pull's own role keeps its writes:
--   select rolname, rolbypassrls from pg_roles where rolname = current_user;
--   select tablename, tableowner from pg_tables where schemaname = 'public';
-- The pull connects as its own role. If that role is the table owner it keeps
-- writing (owners bypass policies unless the table is forced); if it is not, add
-- it to every policy as `for all to <pull_role> using (true) with check (true)`
-- before the importers run again.

begin;

-- who is asking, from the token Supabase already verified
create or replace function public.kfg_my_email() returns text
language sql stable as $$
  select lower(coalesce(nullif(current_setting('request.jwt.claims', true), '')::jsonb ->> 'email', ''))
$$;

-- the agents this account may see
create or replace function public.kfg_scope() returns setof uuid
language sql stable security definer set search_path = public as $$
  with me as (
    select role, agent_id, account_manager_id
    from public.app_users
    where is_active and lower(email) = public.kfg_my_email()
  )
  select a.id from public.agents a, me where me.role = 'admin'
  union
  select a.id from public.agents a, me
    where me.role = 'am' and me.account_manager_id is not null
      and a.account_manager_id = me.account_manager_id
  union
  select a.id from public.agents a, me
    where me.role = 'tl' and me.agent_id is not null
      and (a.id = me.agent_id or a.team_leader_id = me.agent_id)
  union
  select a.id from public.agents a, me
    where me.role = 'agent' and a.id = me.agent_id
$$;

revoke all on function public.kfg_scope() from public;
grant execute on function public.kfg_scope() to authenticated;

-- the roster: a person's own row, their team, or everyone
alter table public.agents enable row level security;
drop policy if exists agents_scope on public.agents;
create policy agents_scope on public.agents
  for select to authenticated
  using (id in (select public.kfg_scope()));

-- the personal tables: every row belongs to one agent
do $$
declare
  t text;
begin
  foreach t in array array[
    'daily_agent_metrics', 'daily_agent_brand_metrics', 'daily_agent_workforce',
    'daily_whatsapp_metrics', 'daily_op_metrics'
  ] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('drop policy if exists %I on public.%I', t || '_scope', t);
    execute format('create policy %I on public.%I for select to authenticated using (agent_id in (select public.kfg_scope()))',
                   t || '_scope', t);
  end loop;
end
$$;

-- the project view step 1 describes must exist before this section matters:
--   create view public.project_daily as select metric_date, sum(calls_offered) as offered, ...
--   from public.daily_agent_metrics group by metric_date;
-- with the view owned by the schema owner, so it reads every row and returns only
-- aggregates. These two tables already carry no person's numbers, so they can be
-- opened to every account now.
do $$
declare
  t text;
begin
  foreach t in array array['daily_brand_metrics', 'daily_queue_fte', 'account_managers'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('drop policy if exists %I on public.%I', t || '_project', t);
    execute format('create policy %I on public.%I for select to authenticated using (true)', t || '_project', t);
  end loop;
end
$$;

-- a view does not inherit the table's policies unless it is told to; without
-- this, the per-person GCA view would hand out every person's rows to everyone
alter view public.agent_gca set (security_invoker = true);

commit;
