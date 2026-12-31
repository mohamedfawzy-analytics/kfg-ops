-- Outbound sales per person, by day and brand.
--
-- The same orders the OB Sales card counts, cut by the agent who took them, so the
-- Sales page and the card are two views of one computation instead of two tables
-- that can drift apart by a factor of eight.
--
-- Its own grain, because the account row and the person rows cannot share a table:
-- daily_ob_sales is one row per brand-day and carries no agent, and putting a
-- person's row beside it broke that table's own key on the first pull.
--
-- Every row is the counts and the amount from his OB tabs under his own conditions
-- (COMP_TYPEID 190, KB 207; SRC_NAME Call Center (Default); ORDERSTATUS Closed),
-- so a person, a brand or the month is one sum over these rows.
begin;

create table if not exists public.daily_ob_sales_agent (
    id bigserial primary key,
    metric_date date not null,
    brand text not null,
    login_id text not null,             -- the agent id his OB tab carries
    agent_id uuid references public.agents(id) on delete set null,
    orders int not null default 0,
    amount numeric(14,3) not null default 0,
    extra jsonb,
    unique (metric_date, brand, login_id)
);
create index if not exists daily_ob_sales_agent_day on public.daily_ob_sales_agent (metric_date, brand);

alter table public.daily_ob_sales_agent enable row level security;

drop policy if exists kfg_read_ob_agent on public.daily_ob_sales_agent;
create policy kfg_read_ob_agent on public.daily_ob_sales_agent for select to authenticated using (true);

grant select on public.daily_ob_sales_agent to authenticated;
grant select, insert, update, delete on public.daily_ob_sales_agent to kfg_pull_writer;
grant usage, select on sequence public.daily_ob_sales_agent_id_seq to kfg_pull_writer;

commit;
