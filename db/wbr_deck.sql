-- The deck's home: one row of HTML that only an account on the access list can read.
--
-- Applied once to the kfg-ops project by its owner (Supabase SQL editor or the
-- management API). The deck workflow only inserts/updates the row afterwards;
-- it never changes this schema.
--
-- Two rows live in this table: id = 1 is the deck HTML, id = 2 is the same deck
-- as a PowerPoint file (base64 in the html column, published by
-- pull/wbr_publish_pptx.py). Both are read through the same policy below, so an
-- account that may see the deck may export it, and nobody else may.
--
-- To give someone the deck:  insert into public.wbr_deck_access (email) values ('their@app.address');
-- To take it away:           delete from public.wbr_deck_access where email = 'their@app.address';

begin;

create table if not exists public.wbr_deck (
  id int primary key,
  html text not null,
  md5 text not null,
  bytes int not null,
  workbook text,
  built_at timestamptz not null default now()
);

create table if not exists public.wbr_deck_access (
  email text primary key,
  note text,
  added_at timestamptz not null default now()
);

alter table public.wbr_deck enable row level security;
alter table public.wbr_deck_access enable row level security;

revoke all on public.wbr_deck from anon, authenticated;
revoke all on public.wbr_deck_access from anon, authenticated;

grant select on public.wbr_deck to authenticated;
grant select, insert, update on public.wbr_deck to kfg_pull_writer;

create or replace function public.deck_allowed() returns boolean
language sql stable security definer set search_path = public
as $fn$
  select exists (
    select 1
      from public.app_users u
      join public.wbr_deck_access a on lower(a.email) = lower(u.email)
     where u.id = auth.uid() and u.is_active
  );
$fn$;

revoke all on function public.deck_allowed() from public;
grant execute on function public.deck_allowed() to authenticated;

drop policy if exists wbr_deck_read on public.wbr_deck;
create policy wbr_deck_read on public.wbr_deck for select to authenticated
  using (public.deck_allowed());

drop policy if exists wbr_deck_write on public.wbr_deck;
create policy wbr_deck_write on public.wbr_deck for insert to kfg_pull_writer
  with check (true);

drop policy if exists wbr_deck_update on public.wbr_deck;
create policy wbr_deck_update on public.wbr_deck for update to kfg_pull_writer
  using (true) with check (true);

insert into public.wbr_deck_access (email, note)
select lower(u.email), 'seeded from the app admin role'
  from public.app_users u
 where u.email is not null and u.role in ('admin', 'owner')
on conflict (email) do nothing;

commit;
