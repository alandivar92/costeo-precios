-- Costeo & Precios: one row per user with the whole app data (products, parts, materials, machines…).
-- Phase 1 design: simple and safe. When inventory/orders arrive, data moves to normalized tables.

create table if not exists public.app_state (
  user_id    uuid primary key references auth.users(id) on delete cascade,
  data       jsonb not null,
  version    int,
  updated_at timestamptz not null default now()
);

alter table public.app_state enable row level security;

create policy "app_state: read own"   on public.app_state for select using (auth.uid() = user_id);
create policy "app_state: insert own" on public.app_state for insert with check (auth.uid() = user_id);
create policy "app_state: update own" on public.app_state for update using (auth.uid() = user_id) with check (auth.uid() = user_id);

-- Automatic history: every save keeps the previous version (protection against mistakes).
create table if not exists public.app_state_history (
  id         bigint generated always as identity primary key,
  user_id    uuid not null references auth.users(id) on delete cascade,
  data       jsonb not null,
  version    int,
  saved_at   timestamptz not null
);

alter table public.app_state_history enable row level security;
create policy "history: read own" on public.app_state_history for select using (auth.uid() = user_id);

create or replace function public.app_state_keep_history() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  -- keep at most one snapshot per 10 minutes so autosave doesn't flood the table
  if not exists (select 1 from app_state_history h where h.user_id = old.user_id and h.saved_at > now() - interval '10 minutes') then
    insert into app_state_history (user_id, data, version, saved_at) values (old.user_id, old.data, old.version, now());
  end if;
  return new;
end $$;

drop trigger if exists app_state_history_trg on public.app_state;
create trigger app_state_history_trg before update on public.app_state
  for each row execute function public.app_state_keep_history();
