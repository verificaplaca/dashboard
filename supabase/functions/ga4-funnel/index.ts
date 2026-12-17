// The Apps Script writer has no access to the database or any other server function.
import { encodeBase64Url } from "jsr:@std/encoding@1/base64url";
import { parseRows, parseSequence } from "./rows.ts";

Deno.serve(async (req) => {
  if (req.method !== "POST") return new Response(null, { status: 405 });
  const token = req.headers.get("x-funnel-key");
  const expected = Deno.env.get("GA4_FUNNEL_WRITER_SHA256")?.replace(/=+$/, "");
  if (
    !token || !expected ||
    encodeBase64Url(
        await crypto.subtle.digest("SHA-256", new TextEncoder().encode(token)),
      ) !== expected
  ) {
    return new Response(null, { status: 403 });
  }
  const body = await req.json().catch(() => null);
  const pending = body?.action === "next";
  const sequence = body?.action === "sequence";
  const rows = pending
    ? {}
    : sequence
    ? parseSequence(body, new Date())
    : parseRows(body, new Date());
  if (!rows) return new Response(null, { status: 400 });
  const key = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const endpoint = pending
    ? "rpc/ga4_next_reports"
    : sequence
    ? "ga4_sequence?on_conflict=start_date,end_date"
    : "ga4_funnel_daily?on_conflict=date";
  const result = await fetch(
    Deno.env.get("SUPABASE_URL") + "/rest/v1/" + endpoint,
    {
      method: "POST",
      headers: {
        apikey: key,
        Authorization: "Bearer " + key,
        "Content-Type": "application/json",
        Prefer: pending
          ? "return=representation"
          : "resolution=merge-duplicates,return=minimal",
      },
      body: JSON.stringify(rows),
    },
  );
  if (pending && result.ok) return Response.json(await result.json());
  return new Response(null, { status: result.ok ? 204 : 502 });
});
