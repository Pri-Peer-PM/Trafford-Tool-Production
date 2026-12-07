create table if not exists public.export_config_admins (
  email text primary key,
  created_at timestamptz not null default now()
);

alter table public.export_config_admins enable row level security;

create or replace function public.is_export_config_admin()
returns boolean
language sql
stable
security definer
set search_path = public
as $$
  select exists (
    select 1
    from public.export_config_admins admins
    where lower(admins.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
  );
$$;

create or replace function public.add_export_config_user(new_email text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  normalized_email text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_email := lower(trim(new_email));
  if normalized_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  insert into public.export_config_allowed_users (email)
  values (normalized_email)
  on conflict (email) do nothing;
end;
$$;

create or replace function public.list_export_config_users()
returns table(email text, created_at timestamptz)
language plpgsql
stable
security definer
set search_path = public
as $$
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  return query
    select users.email, users.created_at
    from public.export_config_allowed_users users
    order by lower(users.email);
end;
$$;

grant execute on function public.is_export_config_admin() to authenticated;
grant execute on function public.add_export_config_user(text) to authenticated;
grant execute on function public.list_export_config_users() to authenticated;
