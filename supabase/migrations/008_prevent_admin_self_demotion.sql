create or replace function public.upsert_export_config_user(target_email text, user_role text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  normalized_email text;
  normalized_role text;
  current_email text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_email := lower(trim(target_email));
  normalized_role := lower(trim(user_role));
  current_email := lower(coalesce(auth.jwt() ->> 'email', ''));
  if normalized_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  if normalized_role not in ('admin', 'user') then
    raise exception 'invalid user role' using errcode = '22023';
  end if;
  if normalized_email = current_email and normalized_role <> 'admin' then
    raise exception 'admins cannot demote their own account' using errcode = '42501';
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
  current_email text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_old_email := lower(trim(old_email));
  normalized_new_email := lower(trim(new_email));
  normalized_role := lower(trim(user_role));
  current_email := lower(coalesce(auth.jwt() ->> 'email', ''));
  if normalized_new_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  if normalized_role not in ('admin', 'user') then
    raise exception 'invalid user role' using errcode = '22023';
  end if;
  if normalized_old_email = current_email and normalized_role <> 'admin' then
    raise exception 'admins cannot demote their own account' using errcode = '42501';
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
