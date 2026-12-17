type Day = { dateStr: string; conv: number; pedidosUpsell: number; funnelCheckouts?: number };
type Campaign = { dateStr: string; impressions: number; clicks: number | null; conversions: number };

// Extend only the native projection. Keep the archived dashboard and its KPI formulas intact.
export function withFunnelFields(source: string) {
  return source
    .replace('conversions,impressions,search_impression_share', 'conversions,clicks,impressions,search_impression_share')
    .replace('impressions: parseInt(r.impressions)', 'clicks: r.clicks == null ? null : Number(r.clicks), impressions: parseInt(r.impressions)')
    .replaceAll('checkouts:     chkMap.get(dateStr)', 'funnelCheckouts: chkMap.get(dateStr), checkouts:     chkMap.get(dateStr)');
}

export type AnalyticsDay = { date: string; sessions: number; searches: number | null; partials: number | null; synced_at: string };
export function conversionFunnel(days: Day[], campaigns: Campaign[], analytics = new Map<string, AnalyticsDay>()) {
  const selected = days.map(day => analytics.get(day.dateStr));
  const dates = new Set(days.map(day => day.dateStr));
  const ads = campaigns.filter(row => dates.has(row.dateStr));
  const sum = (values: (number | null | undefined)[]) =>
    values.length && values.every((v): v is number => v != null && Number.isFinite(v) && v >= 0)
      ? values.reduce((a, b) => a + b, 0) : null;
  // Same paid rows as the Transações card. Upsells are a subset, not additional revenue rows.
  const orders = sum(days.map(day => day.conv));
  const upsells = sum(days.map(day => day.pedidosUpsell));
  const consistent = orders != null && upsells != null && days.every(day =>
    Number.isSafeInteger(day.conv) && Number.isSafeInteger(day.pedidosUpsell) && day.pedidosUpsell <= day.conv);
  return {
    start: days[0]?.dateStr ?? null,
    end: days.at(-1)?.dateStr ?? null,
    impressions: sum(ads.map(row => row.impressions)),
    clicks: sum(ads.map(row => row.clicks)),
    conversions: sum(ads.map(row => row.conversions)),
    visits: sum(selected.map(row => row?.sessions)),
    searches: sum(selected.map(row => row?.searches)),
    partials: sum(selected.map(row => row?.partials)),
    syncedAt: selected.at(-1)?.synced_at ?? null,
    checkouts: sum(days.map(day => day.funnelCheckouts)),
    orders, upsells,
    primaryOrders: consistent ? orders - upsells : null,
  };
}

export type FunnelValues = ReturnType<typeof conversionFunnel>;
export function rate(value: number | null, base: number | null) {
  return value != null && base != null && base > 0 ? value / base * 100 : null;
}

export interface Sequence { counts: number[] | null; synced_at: string | null; pending: boolean }

export function userSteps(counts: number[] | null) {
  const valid = counts?.length === 6 && counts.every((n,i) =>
    Number.isSafeInteger(n) && n >= 0 && (!i || n <= counts[i-1]));
  return ['Visitantes', 'Pesquisou placa', 'Viu consulta base', 'Iniciou checkout', 'Comprou', 'Fez Upsell'].map((label,i) => {
    const value = valid ? counts[i] : null;
    return {label, value, cumulative: rate(value,valid ? counts[0] : null),
      previous: rate(value,valid && i ? counts[i-1] : null)};
  });
}


export interface Payments {
  main: number;
  addons: number;
  main_buyers: number;
  addon_buyers: number;
  missing: number;
}

export function validPayments(value: Payments | null): value is Payments {
  return !!value && [value.main,value.addons,value.main_buyers,value.addon_buyers,value.missing]
    .every(n => Number.isSafeInteger(n) && n >= 0)
    && value.main_buyers <= value.main && value.addon_buyers <= value.addons
    && value.main_buyers + value.addon_buyers + value.missing <= value.main + value.addons;
}

interface FunnelStage {
  label: string;
  value: number | null;
  color: string;
  help: string;
  previous?: number | null;
  cumulative?: number | null;
  sessions?: number | null;
  transactions?: number | null;
}

// Rates stay on the same ordered GA4 cohort, independently of payment coverage.
export function funnelStages(data: FunnelValues, counts: number[] | null, payments: Payments | null = null): FunnelStage[] {
  const [visitors, search, partial, checkout, purchase, upsell] = userSteps(counts);
  return [
    {
      label: 'Impressões Google Ads', value: data.impressions, color: '#6595e4',
      help: 'Quantas vezes nossos anúncios apareceram no Google Ads. Se a mesma pessoa viu o anúncio três vezes, contamos três impressões.',
    },
    {
      label: 'Cliques Google Ads', value: data.clicks, color: '#65b4da', previous: rate(data.clicks, data.impressions),
      help: 'Quantas vezes alguém clicou nos anúncios. O CTR mostra a porcentagem de impressões que geraram um clique.',
    },
    {
      label: 'Visitou o site', value: visitors.value, color: '#65c4cb', sessions: data.visits, cumulative: visitors.cumulative,
      help: 'O GA4 conta uma vez cada visitante ativo que iniciou uma sessão no período, de qualquer canal. Se a mesma pessoa iniciou três sessões, conta como um visitante e três sessões. Os visitantes são a base da conversão acumulada.',
    },
    {
      ...search, color: '#59c9ad',
      help: 'Quantos visitantes enviaram uma placa para pesquisa. Mesmo que alguém pesquise várias placas, conta uma vez nesta etapa.',
    },
    {
      ...partial, color: '#8ccf89',
      help: 'Quantos visitantes abriram a página com a prévia da consulta depois da pesquisa. Medimos a abertura da página, mesmo que o resultado não tenha terminado de carregar.',
    },
    {
      ...checkout, color: '#a4d956',
      help: 'Quantos visitantes começaram o processo de pagamento depois de abrir a consulta base. A compra ainda pode ser abandonada.',
    },
    {
      ...purchase, color: '#a4afe7', value: payments?.main_buyers ?? null,
      transactions: payments?.main ?? data.primaryOrders,
      help: 'Cada cliente do Pagar.me que pagou uma compra principal conta uma vez no período. Se comprou três vezes, são três transações. As taxas usam os visitantes que concluíram a compra após o checkout no GA4.',
    },
    {
      ...upsell, color: '#b1a0df', value: payments?.addon_buyers ?? null,
      transactions: payments?.addons ?? (data.primaryOrders == null ? null : data.upsells),
      help: 'Cada cliente do Pagar.me que pagou por um adicional conta uma vez, mesmo se a compra principal foi antes do período. Cada pagamento adicional é uma transação. As taxas do GA4 consideram quem fez o percurso até o adicional.',
    },
  ];
}
