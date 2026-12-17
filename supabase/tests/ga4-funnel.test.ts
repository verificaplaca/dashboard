import { parseRows } from "../functions/ga4-funnel/rows.ts";
const now = new Date("2026-12-17T12:00:00Z");
const row = { date: "2026-12-16", sessions: 100, searches: 0, partials: null };
Deno.test("stores counts only and preserves missing metrics", () => {
  const r = parseRows([{ ...row, extra: "discard" }], now);
  if (!r || "extra" in r[0] || r[0].searches !== 0 || r[0].partials !== null) {
    throw Error();
  }
});
Deno.test("rejects invalid dates, duplicate days and malformed counts atomically", () => {
  for (
    const items of [
      [row, row],
      [],
      [null],
      [{ ...row, date: "2026-02-30" }],
      [{ ...row, date: "2026-12-18" }],
      [{ ...row, searches: -1 }],
      [{ ...row, sessions: 0.5 }],
    ]
  ) {
    if (parseRows(items, now) !== null) throw Error();
  }
});
