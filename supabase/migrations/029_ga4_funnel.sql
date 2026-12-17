begin;
create table public.ga4_funnel_daily (
  date date primary key,
  sessions integer not null check (sessions >= 0),
  searches integer check (searches >= 0),
  partials integer check (partials >= 0),
  synced_at timestamptz not null default now()
);
alter table public.ga4_funnel_daily enable row level security;
revoke all on public.ga4_funnel_daily from public,anon,authenticated;
grant select on public.ga4_funnel_daily to authenticated;
create policy console_read_ga4 on public.ga4_funnel_daily for select to authenticated
  using ((select console_private.console_role()) is not null);
grant select, insert, update on public.ga4_funnel_daily to service_role;
commit;
