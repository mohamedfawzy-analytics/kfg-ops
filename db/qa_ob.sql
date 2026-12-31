-- Quality (QA) and outbound-sales figures, computed on every pull from the
-- workbook in his Drive. Neither table holds a figure anyone typed: each row is
-- the counts a percentage is built from, so a period or a person is always one
-- sum over a sum and never an average of averages.
begin;

create table if not exists public.daily_qa_metrics (
    id bigserial primary key,
    metric_date date not null,
    source text not null,               -- 'team' = Raya QA, 'kfg' = the client's QA
    queue text not null,                -- IB AR, IB EN, CDM, OB Sales, Survey, WhatsApp, ...
    login_id text not null,             -- the sheet's Agent ID, kept even when the roster has no match
    agent_id uuid references public.agents(id) on delete set null,
    calls int not null default 0,       -- evaluations on that day
    bc_fail int not null default 0,     -- evaluations carrying a BC error
    cc_fail int not null default 0,
    ec_fail int not null default 0,
    nc_sum int not null default 0,      -- the NC values added up
    nc_den int not null default 0,      -- calls x that queue's NC attribute count
    extra jsonb,
    unique (metric_date, source, queue, login_id)
);
create index if not exists daily_qa_metrics_day on public.daily_qa_metrics (metric_date, source, queue);

create table if not exists public.daily_ob_sales (
    id bigserial primary key,
    metric_date date not null,
    brand text not null,
    orders int not null default 0,      -- distinct order numbers on that day
    amount numeric(14,3) not null default 0,
    extra jsonb,
    unique (metric_date, brand)
);
create index if not exists daily_ob_sales_day on public.daily_ob_sales (metric_date);

alter table public.daily_qa_metrics enable row level security;
alter table public.daily_ob_sales enable row level security;

-- the same read rule the other dashboard tables carry: a signed-in user reads,
-- the pull's writer writes, nobody else reaches either table
drop policy if exists kfg_read_qa on public.daily_qa_metrics;
create policy kfg_read_qa on public.daily_qa_metrics for select to authenticated using (true);
drop policy if exists kfg_read_ob on public.daily_ob_sales;
create policy kfg_read_ob on public.daily_ob_sales for select to authenticated using (true);

grant select on public.daily_qa_metrics, public.daily_ob_sales to authenticated;
grant select, insert, update, delete on public.daily_qa_metrics, public.daily_ob_sales to kfg_pull_writer;
grant usage, select on sequence public.daily_qa_metrics_id_seq, public.daily_ob_sales_id_seq to kfg_pull_writer;
commit;
