-- The Nice Guy Washing Services - CRM upgrade (December 2026, part 2)
-- Adds the route planner and door knocking: saved routes, door marks, and gated or open areas.
-- Run this once in Supabase: SQL Editor > New query > paste > Run.
-- It is safe to run again; it skips anything that already exists.

-- ---------- Map spots on customers and plazas (filled in as the app finds them) ----------
alter table public.customers        add column if not exists lat double precision;
alter table public.customers        add column if not exists lng double precision;
alter table public.vendor_locations add column if not exists lat double precision;
alter table public.vendor_locations add column if not exists lng double precision;

-- ---------- Tables ----------

-- One planned route for one day. Stops are kept in order inside the route.
create table if not exists public.routes (
  id            uuid primary key default gen_random_uuid(),
  user_id       uuid not null default auth.uid() references auth.users(id) on delete cascade,
  route_date    date not null,
  name          text not null default 'Route',
  start_time    text not null default '08:00',
  end_time      text not null default '17:00',
  start_address text not null default '',
  start_lat     double precision,
  start_lng     double precision,
  end_home      boolean not null default true,
  cushion       real not null default 1.3,
  stops         jsonb not null default '[]'::jsonb,
  summary       jsonb not null default '{}'::jsonb,
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now()
);

-- A door you knocked on, and how it went.
create table if not exists public.doors (
  id          uuid primary key default gen_random_uuid(),
  user_id     uuid not null default auth.uid() references auth.users(id) on delete cascade,
  lat         double precision not null,
  lng         double precision not null,
  address     text not null default '',
  status      text not null default 'not_home' check (status in ('not_home','talked','not_interested','lead')),
  note        text not null default '',
  customer_id uuid references public.customers(id) on delete set null,
  created_at  timestamptz not null default now(),
  updated_at  timestamptz not null default now()
);

-- Your own marks: a neighborhood you drew, or a gated area from the map that you marked open (semi-gated).
create table if not exists public.area_marks (
  id         uuid primary key default gen_random_uuid(),
  user_id    uuid not null default auth.uid() references auth.users(id) on delete cascade,
  name       text not null default '',
  status     text not null default 'gated' check (status in ('gated','open')),
  osm_id     text,
  geometry   jsonb,
  created_at timestamptz not null default now()
);

create index if not exists routes_date_idx on public.routes (user_id, route_date);
create index if not exists doors_user_idx on public.doors (user_id);
create index if not exists area_marks_user_idx on public.area_marks (user_id);

-- ---------- Security: each logged-in user sees only their own rows ----------

alter table public.routes     enable row level security;
alter table public.doors      enable row level security;
alter table public.area_marks enable row level security;

drop policy if exists "own routes" on public.routes;
create policy "own routes" on public.routes
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

drop policy if exists "own doors" on public.doors;
create policy "own doors" on public.doors
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

drop policy if exists "own area_marks" on public.area_marks;
create policy "own area_marks" on public.area_marks
  for all to authenticated
  using (user_id = auth.uid())
  with check (user_id = auth.uid());

-- Anonymous visitors get nothing.
revoke all on public.routes     from anon;
revoke all on public.doors      from anon;
revoke all on public.area_marks from anon;

-- Let the app see the new tables right away.
notify pgrst, 'reload schema';
