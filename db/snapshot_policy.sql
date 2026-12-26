-- Run once in the Supabase SQL editor. kfg_snapshot holds person-level rows.
drop policy if exists kfg_snapshot_read on public.kfg_snapshot;
create policy kfg_snapshot_read on public.kfg_snapshot for select to authenticated
  using (exists (select 1 from public.app_users u
                  where u.id = auth.uid() and u.is_active and u.role = 'admin'));
