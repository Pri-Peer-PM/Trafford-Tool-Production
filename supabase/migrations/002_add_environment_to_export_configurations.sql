alter table public.export_configurations
  add column if not exists environment text not null default 'development';

create index if not exists export_configurations_environment_created_at_idx
  on public.export_configurations (environment, created_at desc);
