begin;
-- One report per exact interval. Summing daily distinct users would count returning visitors twice.
create table public.ga4_sequence (
  start_date date not null,
  end_date date not null,
  counts integer[],
  synced_at timestamptz,
  requested_at timestamptz default now(),
  attempts int not null default 0,
  primary key(start_date,end_date),
  check (start_date >= date '2026-01-01' and end_date >= start_date),
  check (counts is null or (cardinality(counts)=6 and array_position(counts,null) is null
    and counts[1]>=counts[2] and counts[2]>=counts[3] and counts[3]>=counts[4]
    and counts[4]>=counts[5] and counts[5]>=counts[6] and counts[6]>=0))
);
alter table public.ga4_sequence enable row level security;
revoke all on public.ga4_sequence from public,anon,authenticated;
grant select,insert,update on public.ga4_sequence to service_role;

create function public.console_ga4_sequence(p_start date,p_end date) returns jsonb
language plpgsql security definer set search_path='' as $$
declare
  today date := (now() at time zone 'America/Sao_Paulo')::date;
  r public.ga4_sequence;
begin
  if console_private.console_role() is null or p_start is null or p_end is null
     or p_start < date '2026-01-01' or p_end < p_start or p_end > today
  then raise exception 'Intervalo ou acesso inválido'; end if;
  insert into public.ga4_sequence as s(start_date,end_date) values(p_start,p_end)
  on conflict(start_date,end_date) do update set requested_at=now(), attempts=0
  where (s.requested_at is null and s.synced_at < now()-interval '1 hour'
         and (p_end >= today-3 or s.synced_at < ((p_end+4)::timestamp at time zone 'America/Sao_Paulo')))
     or (s.attempts>=3 and s.requested_at < now()-interval '30 minutes');
  select * into r from public.ga4_sequence where start_date=p_start and end_date=p_end;
  return jsonb_build_object('counts',r.counts,'synced_at',r.synced_at,
    'pending',r.requested_at is not null and r.attempts<3);
end $$;
revoke all on function public.console_ga4_sequence(date,date) from public,anon;
grant execute on function public.console_ga4_sequence(date,date) to authenticated;

create function public.ga4_next_reports() returns table(start_date date,end_date date)
language sql security definer set search_path='' as $$
  with todo as (
    select t.start_date,t.end_date from public.ga4_sequence t
    where requested_at is not null and attempts<3 order by requested_at limit 4 for update skip locked
  )
  update public.ga4_sequence g set attempts=g.attempts+1 from todo t
  where g.start_date=t.start_date and g.end_date=t.end_date returning g.start_date,g.end_date;
$$;
revoke all on function public.ga4_next_reports() from public,anon,authenticated;
grant execute on function public.ga4_next_reports() to service_role;
commit;
