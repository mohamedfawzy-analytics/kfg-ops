-- Each account reads only the people it was given.
--
-- His requirement: "each person sees only what he assigns". The page hides other
-- people's numbers in the browser, which protects nothing: any signed-in account
-- can read every table through the API. These policies move that rule into the
-- database, so the rows never leave it for an account that was not given them.
--
-- Applied once to the kfg-ops project by its owner (Supabase SQL editor).
-- Re-running replaces each policy; nothing is dropped that holds data.
--
-- Who sees what, from app_users (email, role, agent_id, account_manager_id):
--   admin  -> every agent
--   am     -> the agents under that account manager
--   tl     -> that team leader and the agents under them
--   agent  -> that agent alone
--   anyone else, including visitor -> no personal rows at all
-- Project-level tables carry no person's numbers (brand orders and sales, queue
-- FTE), so every signed-in account may read them; that is what the Project tab
-- draws, and it is the only thing the visitor account should be able to see.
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

-- the project's own totals: no person's numbers, so any signed-in account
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
