-- Run once in Supabase Dashboard > SQL Editor.

create schema if not exists private;
revoke all on schema private from public, anon;
grant usage on schema private to authenticated;

create table if not exists public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  display_name text not null check (char_length(trim(display_name)) between 1 and 30),
  role text not null default 'user' check (role in ('user', 'manager')),
  created_at timestamptz not null default now()
);

create table if not exists public.orders (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null references auth.users(id) on delete cascade,
  customer_name text not null check (char_length(trim(customer_name)) between 1 and 30),
  item_count integer not null check (item_count > 0),
  total integer not null check (total >= 0),
  items jsonb not null,
  created_at timestamptz not null default now()
);

create index if not exists orders_created_at_idx on public.orders(created_at);
create index if not exists orders_user_id_idx on public.orders(user_id);

revoke all on table public.profiles, public.orders from public, anon;
grant select, insert, update on public.profiles to authenticated;
grant select, insert, delete on public.orders to authenticated;

create or replace function private.is_manager()
returns boolean
language sql
stable
security definer
set search_path = ''
as $$
  select exists (
    select 1 from public.profiles
    where id = (select auth.uid()) and role = 'manager'
  );
$$;

revoke all on function private.is_manager() from public, anon;
grant execute on function private.is_manager() to authenticated;

create or replace function public.get_order_totals()
returns table(total_cups bigint, total_amount bigint)
language sql
stable
security definer
set search_path = ''
as $$
  select coalesce(sum(item_count), 0)::bigint,
         coalesce(sum(total), 0)::bigint
  from public.orders;
$$;

revoke all on function public.get_order_totals() from public, anon;
grant execute on function public.get_order_totals() to authenticated;

alter table public.profiles enable row level security;
alter table public.orders enable row level security;

drop policy if exists "members read own profile or managers read all" on public.profiles;
create policy "members read own profile or managers read all"
  on public.profiles for select to authenticated
  using (id = (select auth.uid()) or (select private.is_manager()));

drop policy if exists "anonymous members create their user profile" on public.profiles;
create policy "anonymous members create their user profile"
  on public.profiles for insert to authenticated
  with check (
    id = (select auth.uid())
    and role = 'user'
    and (select auth.jwt() ->> 'is_anonymous') = 'true'
  );

drop policy if exists "anonymous members update their own name" on public.profiles;
create policy "anonymous members update their own name"
  on public.profiles for update to authenticated
  using (
    id = (select auth.uid())
    and role = 'user'
    and (select auth.jwt() ->> 'is_anonymous') = 'true'
  )
  with check (
    id = (select auth.uid())
    and role = 'user'
    and (select auth.jwt() ->> 'is_anonymous') = 'true'
  );

drop policy if exists "members read own orders and managers read all" on public.orders;
create policy "members read own orders and managers read all"
  on public.orders for select to authenticated
  using (user_id = (select auth.uid()) or (select private.is_manager()));

drop policy if exists "members submit orders under their own name" on public.orders;
create policy "members submit orders under their own name"
  on public.orders for insert to authenticated
  with check (
    user_id = (select auth.uid())
    and exists (
      select 1 from public.profiles p
      where p.id = (select auth.uid())
        and p.display_name = customer_name
    )
  );

drop policy if exists "managers delete all orders" on public.orders;
create policy "managers delete all orders"
  on public.orders for delete to authenticated
  using ((select private.is_manager()));

