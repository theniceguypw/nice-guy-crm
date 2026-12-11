-- The Nice Guy Washing Services - CRM upgrade (December 2026)
-- Adds Commercial photos: vendors, their locations, and each cleaning visit.
-- Run this once in Supabase: SQL Editor > New query > paste > Run.
-- It is safe to run again; it skips anything that already exists.

-- ---------- Tables ----------

-- A company you clean for on a schedule (Prologic first).
create table if not exists public.vendors (
  id           uuid primary key default gen_random_uuid(),
  user_id      uuid not null default auth.uid() references auth.users(id) on delete cascade,
  name         text not null,
  contact_name text not null default '',
  email        text not null default '',
  cc_email     text not null default '',
  service      text not null default 'Pressure Washing',
  created_at   timestamptz not null default now()
);

-- Each property you clean for that vendor.
create table if not exists public.vendor_locations (
  id          uuid primary key default gen_random_uuid(),
  user_id     uuid not null default auth.uid() references auth.users(id) on delete cascade,
  vendor_id   uuid not null references public.vendors(id) on delete cascade,
  name        text not null,
  address     text not null default '',
  sort_order  integer not null default 0,
  active      boolean not null default true,
  created_at  timestamptz not null default now()
);

-- One cleaning day at one location, and whether the photos went out.
create table if not exists public.location_visits (
  id               uuid primary key default gen_random_uuid(),
  user_id          uuid not null default auth.uid() references auth.users(id) on delete cascade,
  location_id      uuid not null references public.vendor_locations(id) on delete cascade,
  visit_date       date not null,
  photos_sent      boolean not null default false,
  photos_sent_at   timestamptz,
  outlook_event_id text,
  created_at       timestamptz not null default now(),
  unique (location_id, visit_date)
);

create index if not exists vendor_locations_vendor_idx on public.vendor_locations (vendor_id, sort_order);
create index if not exists location_visits_date_idx on public.location_visits (user_id, visit_date);
create index if not exists follow_ups_open_idx on public.follow_ups (user_id, done, due_at);

-- ---------- Security: each logged-in user sees only their own rows ----------

alter table public.vendors          enable row level security;
alter table public.vendor_locations enable row level security;
alter table public.location_visits  enable row level security;

drop policy if exists "own vendors" on public.vendors;
create policy "own vendors" on public.vendors
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

drop policy if exists "own vendor_locations" on public.vendor_locations;
create policy "own vendor_locations" on public.vendor_locations
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

drop policy if exists "own location_visits" on public.location_visits;
create policy "own location_visits" on public.location_visits
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

-- Anonymous visitors get nothing.
revoke all on public.vendors          from anon;
revoke all on public.vendor_locations from anon;
revoke all on public.location_visits  from anon;

-- Let the app see the new tables right away.
notify pgrst, 'reload schema';
