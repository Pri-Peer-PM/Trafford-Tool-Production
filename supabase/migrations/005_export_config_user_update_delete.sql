create or replace function public.update_export_config_user(old_email text, new_email text)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  normalized_old_email text;
  normalized_new_email text;
begin
  if not public.is_export_config_admin() then
    raise exception 'not an export configuration admin' using errcode = '42501';
  end if;
  normalized_old_email := lower(trim(old_email));
  normalized_new_email := lower(trim(new_email));
  if normalized_new_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'invalid email address' using errcode = '22023';
  end if;
  update public.export_config_allowed_users
  set email = normalized_new_email
  where lower(email) = normalized_old_email;
  if not found then
    raise exception 'approved user not found' using errcode = 'P0002';
  end if;
end;
$$;

grant execute on function public.update_export_config_user(text, text) to authenticated;
grant delete on public.export_config_allowed_users to authenticated;

create policy "Admins can delete approved users"
  on public.export_config_allowed_users
  for delete
  to authenticated
  using (public.is_export_config_admin());
