create extension if not exists pgcrypto with schema extensions;

create table public.units (
  id uuid primary key default gen_random_uuid(),
  name text not null check (length(trim(name)) > 0),
  created_at timestamptz not null default now()
);

create table public.unit_memberships (
  unit_id uuid not null references public.units(id) on delete cascade,
  user_id uuid not null references auth.users(id) on delete cascade,
  role text not null default 'leader' check (role in ('owner', 'leader')),
  created_at timestamptz not null default now(),
  primary key (unit_id, user_id)
);

create table public.unit_rosters (
  unit_id uuid primary key references public.units(id) on delete cascade,
  payload jsonb not null,
  updated_at timestamptz not null default now(),
  updated_by uuid references auth.users(id) on delete set null
);

create table public.outing_plans (
  unit_id uuid not null references public.units(id) on delete cascade,
  outing_id text not null,
  payload jsonb not null,
  updated_at timestamptz not null default now(),
  updated_by uuid references auth.users(id) on delete set null,
  primary key (unit_id, outing_id)
);

create index unit_memberships_user_id_idx on public.unit_memberships(user_id);

alter table public.units enable row level security;
alter table public.unit_memberships enable row level security;
alter table public.unit_rosters enable row level security;
alter table public.outing_plans enable row level security;

create policy "Members can read their units"
  on public.units for select to authenticated
  using (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = units.id
        and membership.user_id = (select auth.uid())
    )
  );

create policy "Members can read their own memberships"
  on public.unit_memberships for select to authenticated
  using (user_id = (select auth.uid()));

create policy "Members can read their unit roster"
  on public.unit_rosters for select to authenticated
  using (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = unit_rosters.unit_id
        and membership.user_id = (select auth.uid())
    )
  );

create policy "Members can create their unit roster"
  on public.unit_rosters for insert to authenticated
  with check (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = unit_rosters.unit_id
        and membership.user_id = (select auth.uid())
    )
  );

create policy "Members can update their unit roster"
  on public.unit_rosters for update to authenticated
  using (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = unit_rosters.unit_id
        and membership.user_id = (select auth.uid())
    )
  )
  with check (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = unit_rosters.unit_id
        and membership.user_id = (select auth.uid())
    )
  );

create policy "Members can manage their unit outing plans"
  on public.outing_plans for all to authenticated
  using (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = outing_plans.unit_id
        and membership.user_id = (select auth.uid())
    )
  )
  with check (
    exists (
      select 1 from public.unit_memberships membership
      where membership.unit_id = outing_plans.unit_id
        and membership.user_id = (select auth.uid())
    )
  );

revoke all on public.units, public.unit_memberships, public.unit_rosters, public.outing_plans from public, anon, authenticated;
grant select on public.units, public.unit_memberships to authenticated;
grant select, insert, update, delete on public.unit_rosters, public.outing_plans to authenticated;

-- Provision units and memberships through the Supabase dashboard or a trusted admin process.
-- Never add a client policy that allows users to grant themselves unit membership.
