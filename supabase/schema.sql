create type public.app_role as enum ('admin', 'operator', 'shipping', 'chief');
create type public.charging_status as enum ('draft', 'submitted', 'confirmed');

create table public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  name text not null,
  role public.app_role not null default 'operator',
  active boolean not null default true,
  created_at timestamptz not null default now()
);

create table public.groups (
  code text primary key check (code in ('A', 'B', 'C')),
  name text not null,
  active boolean not null default true
);

create table public.chargings (
  id uuid primary key default gen_random_uuid(),
  number text not null,
  product_name text not null default 'AD12.1 SHIN',
  group_code text not null references public.groups(code),
  pic_name text not null,
  operator_id uuid references public.profiles(id),
  operator_name text not null,
  status public.charging_status not null default 'draft',
  work_date date not null default current_date,
  created_at timestamptz not null default now(),
  submitted_at timestamptz,
  confirmed_at timestamptz,
  unique (number, work_date)
);

create table public.weighing_items (
  id uuid primary key default gen_random_uuid(),
  charging_id uuid not null references public.chargings(id) on delete cascade,
  sequence integer not null check (sequence > 0),
  operator_weight numeric(12, 2) not null check (operator_weight > 0),
  final_weight numeric(12, 2) not null check (final_weight > 0),
  note text not null default '',
  correction_note text,
  created_at timestamptz not null default now(),
  unique (charging_id, sequence)
);

create table public.audit_logs (
  id uuid primary key default gen_random_uuid(),
  actor_id uuid references public.profiles(id),
  actor_name text not null,
  action text not null,
  target text not null,
  created_at timestamptz not null default now()
);

create index chargings_status_created_idx on public.chargings (status, created_at desc);
create index chargings_group_created_idx on public.chargings (group_code, created_at desc);
create index weighing_items_charging_idx on public.weighing_items (charging_id, sequence);
create index audit_logs_created_idx on public.audit_logs (created_at desc);

alter table public.profiles enable row level security;
alter table public.groups enable row level security;
alter table public.chargings enable row level security;
alter table public.weighing_items enable row level security;
alter table public.audit_logs enable row level security;

create or replace function public.current_role()
returns public.app_role
language sql
stable
security definer
as $$
  select role from public.profiles where id = auth.uid()
$$;

create policy "profiles visible to authenticated users"
on public.profiles for select
to authenticated
using (true);

create policy "admin manages profiles"
on public.profiles for all
to authenticated
using (public.current_role() = 'admin')
with check (public.current_role() = 'admin');

create policy "master data visible to demo users"
on public.groups for select
to anon, authenticated
using (true);

create policy "chargings visible by demo users"
on public.chargings for select
to anon, authenticated
using (true);

create policy "demo users create chargings"
on public.chargings for insert
to anon, authenticated
with check (true);

create policy "demo users update chargings"
on public.chargings for update
to anon, authenticated
using (true)
with check (true);

create policy "items visible by demo users"
on public.weighing_items for select
to anon, authenticated
using (true);

create policy "demo users create items"
on public.weighing_items for insert
to anon, authenticated
with check (true);

create policy "demo users update items"
on public.weighing_items for update
to anon, authenticated
using (true)
with check (true);

create policy "demo users delete items"
on public.weighing_items for delete
to anon, authenticated
using (true);

create policy "audit visible to demo users"
on public.audit_logs for select
to anon, authenticated
using (true);

create policy "demo users create audit logs"
on public.audit_logs for insert
to anon, authenticated
with check (true);

insert into public.groups (code, name)
values ('A', 'Grup A'), ('B', 'Grup B'), ('C', 'Grup C')
on conflict (code) do nothing;
