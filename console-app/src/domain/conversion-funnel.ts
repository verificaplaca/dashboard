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
    orders: sum(days.map(day => day.conv)),
    upsells: sum(days.map(day => day.pedidosUpsell)),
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
  return ['Visitantes', 'Buscaram placa', 'Viram a parcial', 'Iniciaram checkout', 'Compraram', 'Com adicional'].map((label,i) => {
    const value = valid ? counts[i] : null;
    return {label, value, cumulative: rate(value,valid ? counts[0] : null),
      previous: rate(value,valid && i ? counts[i-1] : null)};
  });
}
