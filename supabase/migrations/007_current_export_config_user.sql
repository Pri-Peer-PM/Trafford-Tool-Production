create or replace function public.get_current_export_config_user()
returns table(email text, role text)
language sql
stable
security definer
set search_path = public
as $$
  select
    lower(coalesce(auth.jwt() ->> 'email', '')),
    coalesce((
      select users.role
      from public.export_config_allowed_users users
      where lower(users.email) = lower(coalesce(auth.jwt() ->> 'email', ''))
    ), 'not approved');
$$;

grant execute on function public.get_current_export_config_user() to authenticated;
