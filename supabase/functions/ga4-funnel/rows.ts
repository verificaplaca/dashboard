export function parseRows(input: unknown, now: Date) {
  if (!Array.isArray(input) || !input.length || input.length > 800) return null;
  const seen = new Set<string>();
  const result = [];
  const count = (x: unknown) =>
    typeof x === "number" && Number.isSafeInteger(x) && x >= 0 &&
    x < 2147483648;
  for (const row of input) {
    const { date, sessions, searches, partials } = row ?? {};
    if (
      typeof date !== "string" || !/^\d{4}-\d\d-\d\d$/.test(date) ||
      date < "2026-01-01" ||
      !Number.isFinite(Date.parse(date)) ||
      new Date(date).toISOString().slice(0, 10) !== date ||
      date > now.toISOString().slice(0, 10) || seen.has(date) ||
      !count(sessions) ||
      (searches !== null && !count(searches)) ||
      (partials !== null && !count(partials))
    ) return null;
    seen.add(date);
    result.push({
      date,
      sessions,
      searches,
      partials,
      synced_at: now.toISOString(),
    });
  }
  return result;
}

export function parseSequence(input: unknown, now: Date) {
  if (!input || typeof input !== "object") return null;
  const { start_date, end_date, counts } = input as Record<string, unknown>;
  if (
    ![start_date, end_date].every((date) =>
      parseRows([{ date, sessions: 0, searches: null, partials: null }], now)
    ) ||
    String(start_date) > String(end_date) || !Array.isArray(counts) ||
    counts.length !== 6 ||
    !counts.every((n, i) =>
      Number.isSafeInteger(n) && n >= 0 && n < 2147483648 &&
      (!i || counts[i - 1] >= n)
    )
  ) return null;
  return {
    start_date,
    end_date,
    counts,
    synced_at: now.toISOString(),
    requested_at: null,
    attempts: 0,
  };
}
