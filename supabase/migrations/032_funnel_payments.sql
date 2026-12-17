begin;
create function public.console_funnel_payments(p_start date,p_end date) returns jsonb
language plpgsql stable security definer set search_path='' as $$
begin
  if console_private.console_role() is null or p_start is null or p_end is null
     or p_start < date '2026-01-01' or p_end < p_start
     or p_end > (now() at time zone 'America/Sao_Paulo')::date
  then raise exception 'Intervalo ou acesso inválido'; end if;
  return (
    -- One row per paid order, even if several items are add-ons.
    with paid as materialized (
      select nullif(o.customer_id,'') as buyer, exists(
        select 1 from public.order_items i
        where i.provider='pagarme' and i.provider_order_id=o.provider_order_id
          and i.addon_key is not null
      ) as extra
      from public.orders o
      where o.provider='pagarme' and o.status in ('paid','delivered','authorized')
        and (coalesce(o.paid_at,o.created_at) at time zone 'America/Sao_Paulo')::date between p_start and p_end
    )
    select jsonb_build_object(
      'main',count(*) filter(where not extra),
      'addons',count(*) filter(where extra),
      'main_buyers',count(distinct buyer) filter(where not extra),
      'addon_buyers',count(distinct buyer) filter(where extra),
      'missing',count(*) filter(where buyer is null)
    ) from paid
  );
end $$;
revoke all on function public.console_funnel_payments(date,date) from public,anon;
grant execute on function public.console_funnel_payments(date,date) to authenticated;
notify pgrst,'reload schema';
commit;
