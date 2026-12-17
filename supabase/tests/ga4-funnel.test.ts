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

import { parseSequence } from "../functions/ga4-funnel/rows.ts";
Deno.test("ordered funnel accepts only complete, non-increasing user counts", () => {
  const good = {
    start_date: "2026-12-01",
    end_date: "2026-12-16",
    counts: [144331, 116611, 112307, 7182, 6000, 1619],
  };
  if (!parseSequence(good, now)) throw Error();
  for (
    const counts of [[3, 2, 1, 0, 0, 1], [4, 3], [], [6, 5, 4, 3, 2, null], [
      6,
      5,
      4,
      3,
      2,
      -1,
    ]]
  ) {
    if (parseSequence({ ...good, counts }, now)) throw Error();
  }
  if (parseSequence({ ...good, start_date: "2026-12-17" }, now)) throw Error();
});
