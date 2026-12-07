create table if not exists public.export_config_allowed_users (
  email text primary key,
  created_at timestamptz not null default now()
);

alter table public.export_config_allowed_users enable row level security;
revoke all on public.export_config_allowed_users from anon, authenticated;

create or replace function public.is_export_config_user()
returns boolean
language sql
stable
security definer
set search_path = public
as $$
  select exists (
    select 1
    from public.export_config_allowed_users allowed
    where lower(allowed.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
  );
$$;

revoke execute on function public.is_export_config_user() from public, anon;
grant execute on function public.is_export_config_user() to authenticated;

drop policy if exists "Allow export configuration inserts" on public.export_configurations;
revoke insert on public.export_configurations from anon;
revoke insert on public.export_configurations from authenticated;

grant insert, select on public.export_configurations to authenticated;

create policy "Approved users can insert export configurations"
  on public.export_configurations
  for insert
  to authenticated
  with check (public.is_export_config_user());

create policy "Approved users can read export configurations"
  on public.export_configurations
  for select
  to authenticated
  using (public.is_export_config_user());
