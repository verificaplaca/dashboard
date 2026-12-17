// The Apps Script writer has no access to the database or any other server function.
import { encodeBase64Url } from "jsr:@std/encoding@1/base64url";
import { parseRows } from "./rows.ts";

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
  const rows = parseRows(await req.json().catch(() => null), new Date());
  if (!rows) return new Response(null, { status: 400 });
  const key = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const result = await fetch(
    Deno.env.get("SUPABASE_URL") + "/rest/v1/ga4_funnel_daily?on_conflict=date",
    {
      method: "POST",
      headers: {
        apikey: key,
        Authorization: "Bearer " + key,
        "Content-Type": "application/json",
        Prefer: "resolution=merge-duplicates,return=minimal",
      },
      body: JSON.stringify(rows),
    },
  );
  return new Response(null, { status: result.ok ? 204 : 502 });
});
