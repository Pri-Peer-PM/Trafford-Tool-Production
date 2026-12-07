create table if not exists public.export_configurations (
  id uuid primary key default gen_random_uuid(),
  client_name text not null,
  client_key text not null,
  site_code text not null,
  site_name text not null,
  rule_prefix text not null,
  status text not null,
  exported_by text not null,
  environment text not null default 'development',
  created_at timestamptz not null default now()
);

create index if not exists export_configurations_created_at_idx
  on public.export_configurations (created_at desc);

create index if not exists export_configurations_client_site_idx
  on public.export_configurations (client_key, site_code);

create index if not exists export_configurations_environment_created_at_idx
  on public.export_configurations (environment, created_at desc);

alter table public.export_configurations enable row level security;

grant insert on public.export_configurations to anon, authenticated;

drop policy if exists "Allow export configuration inserts" on public.export_configurations;

create policy "Allow export configuration inserts"
  on public.export_configurations
  for insert
  to anon, authenticated
  with check (true);

-- Intentionally no SELECT policy: saved configurations can be inserted by the
-- public app, but cannot be listed or read through the anonymous Supabase API.
