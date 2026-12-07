alter table public.export_config_allowed_users
add column if not exists role text not null default 'user';

update public.export_config_allowed_users users
set role = 'admin'
where exists (
  select 1
  from public.export_config_admins admins
  where lower(admins.email) = lower(users.email)
);

insert into public.export_config_allowed_users (email, role)
select lower(admins.email), 'admin'
from public.export_config_admins admins
where not exists (
  select 1
  from public.export_config_allowed_users users
  where lower(users.email) = lower(admins.email)
)
on conflict (email) do nothing;

create or replace function public.is_export_config_admin()
returns boolean
language sql
stable
security definer
set search_path = public
as $$
  select exists (
    select 1
    from public.export_config_allowed_users users
    where lower(users.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
      and users.role = 'admin'
  );
$$;

create or replace function public.list_export_config_users_with_roles()
returns table(email text, role text, created_at timestamptz)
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
    select users.email, users.role, users.created_at
    from public.export_config_allowed_users users
    order by lower(users.email);
end;
$$;

create or replace function public.upsert_export_config_user(target_email text, user_role text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  normalized_email text;
  normalized_role text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_email := lower(trim(target_email));
  normalized_role := lower(trim(user_role));
  if normalized_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  if normalized_role not in ('admin', 'user') then
    raise exception 'invalid user role' using errcode = '22023';
  end if;
  insert into public.export_config_allowed_users (email, role)
  values (normalized_email, normalized_role)
  on conflict (email) do update set role = excluded.role;
end;
$$;

create or replace function public.update_export_config_user_details(old_email text, new_email text, user_role text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  normalized_old_email text;
  normalized_new_email text;
  normalized_role text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_old_email := lower(trim(old_email));
  normalized_new_email := lower(trim(new_email));
  normalized_role := lower(trim(user_role));
  if normalized_new_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  if normalized_role not in ('admin', 'user') then
    raise exception 'invalid user role' using errcode = '22023';
  end if;
  update public.export_config_allowed_users
  set email = normalized_new_email,
      role = normalized_role
  where lower(email) = normalized_old_email;
  if not found then
    raise exception 'approved user not found' using errcode = 'P0002';
  end if;
end;
$$;

grant execute on function public.list_export_config_users_with_roles() to authenticated;
grant execute on function public.upsert_export_config_user(text, text) to authenticated;
grant execute on function public.update_export_config_user_details(text, text, text) to authenticated;
