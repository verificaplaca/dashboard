-- Cover period-wide distinct customer counts without fetching order payloads.
create index concurrently if not exists ix_orders_funnel_pagarme
on public.orders (((coalesce(paid_at,created_at) at time zone 'America/Sao_Paulo')::date))
include (paid_at,created_at,provider_order_id,customer_id)
where provider='pagarme' and status in ('paid','delivered','authorized');
