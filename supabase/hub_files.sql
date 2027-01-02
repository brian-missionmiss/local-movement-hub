-- Hub files stored in SharePoint. The Hub keeps only this list; the files themselves live in the SharePoint site.
-- These rules decide who can see and add each file. api/files.js asks the database with the person's own sign-in,
-- so a file can be opened only when the person is allowed to see its row here.
-- Safe to run more than once. Changes nothing that exists today except adding one empty column to board documents.

create table if not exists public.lm_files (
  id          uuid primary key default gen_random_uuid(),
  title       text not null check (length(btrim(title)) between 1 and 200),
  category    text not null default 'Other' check (length(category) <= 60),
  audience    text not null check (audience in ('public', 'coordinator', 'movement', 'admin')),
  movement_id uuid references public.lm_movements(id) on delete restrict,
  item_id     text not null unique check (item_id ~ '^[A-Za-z0-9!_-]{5,200}$'),
  file_name   text not null check (length(file_name) between 1 and 260),
  file_size   bigint,
  created_by  uuid default auth.uid(),
  created_at  timestamptz not null default now(),
  constraint lm_files_movement_ck check ((audience = 'movement') = (movement_id is not null))
);
create index if not exists lm_files_movement_idx on public.lm_files (movement_id);

alter table public.lm_board_documents add column if not exists item_id text;

-- The movement of the signed-in, active coordinator. Null for everyone else.
create or replace function public.lm_my_coordinator_movement() returns uuid
language sql stable security definer set search_path = public as $$
  select movement_id from public.lm_profiles where id = auth.uid() and role = 'coordinator' and active;
$$;
create or replace function public.lm_is_coordinator() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.lm_profiles where id = auth.uid() and role = 'coordinator' and active);
$$;

alter table public.lm_files enable row level security;
revoke all on public.lm_files from anon, authenticated;
grant select on public.lm_files to anon, authenticated;
grant insert, delete on public.lm_files to authenticated;
grant update (title, category) on public.lm_files to authenticated;

drop policy if exists lm_files_read on public.lm_files;
create policy lm_files_read on public.lm_files for select to anon, authenticated using (
  audience = 'public'
  or public.lm_is_admin()
  or (audience = 'coordinator' and public.lm_is_coordinator())
  or (audience = 'movement' and movement_id = public.lm_my_coordinator_movement())
);
drop policy if exists lm_files_add on public.lm_files;
create policy lm_files_add on public.lm_files for insert to authenticated with check (
  created_by = auth.uid()
  and (public.lm_is_admin() or (audience = 'movement' and movement_id = public.lm_my_coordinator_movement()))
);
drop policy if exists lm_files_edit on public.lm_files;
create policy lm_files_edit on public.lm_files for update to authenticated using (public.lm_is_admin()) with check (public.lm_is_admin());
drop policy if exists lm_files_remove on public.lm_files;
create policy lm_files_remove on public.lm_files for delete to authenticated using (
  public.lm_is_admin()
  or (audience = 'movement' and movement_id = public.lm_my_coordinator_movement() and created_by = auth.uid())
);
