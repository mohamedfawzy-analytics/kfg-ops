-- The TL KPIs tab, as his sheet states it: the KPI list, the weight of each KPI
-- and the target. One row per KPI, in the sheet's own order. Nothing here is a
-- person: the people come from the Master Sheet, the KPIs come from this table.
create table if not exists public.tl_kpis (
  id        bigserial primary key,
  block     text,          -- Type column: IB, CDM & Survey
  objective text,          -- Objective column: Service Metrics, Efficiency, Quality, ...
  item      text not null, -- Item column: the KPI as he names it
  weightage numeric,       -- Weightage column
  target    text,          -- Target column, kept exactly as the sheet spells it (">=99.5%", "0.99", "150")
  remarks   text,
  sort      integer not null default 0
);

alter table public.tl_kpis enable row level security;
grant select on public.tl_kpis to authenticated;
grant select, insert, update, delete on public.tl_kpis to kfg_pull_writer;
grant usage, select on sequence public.tl_kpis_id_seq to kfg_pull_writer;

drop policy if exists tl_kpis_read on public.tl_kpis;
create policy tl_kpis_read on public.tl_kpis for select to authenticated using (true);
