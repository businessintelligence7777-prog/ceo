// Supabase Edge Function: register
// Receives a registration from the landing page and saves it in public.registrations
// together with the ad it came from. Follow-up with registrants happens on WhatsApp.
import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "jsr:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "content-type",
};
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { ...CORS, "Content-Type": "application/json" } });

const clean = (v: unknown, max: number) => String(v ?? "").replace(/[\r\n\t]+/g, " ").trim().slice(0, max);

const supabase = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, {
  auth: { persistSession: false },
});

Deno.serve(async (req: Request) => {
  if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: CORS });
  if (req.method !== "POST") return json({ ok: false, error: "method" }, 405);

  let p: Record<string, unknown> = {};
  try {
    const type = req.headers.get("content-type") || "";
    if (type.includes("application/json")) p = await req.json();
    else p = Object.fromEntries(new URLSearchParams(await req.text()));
  } catch (_) {
    return json({ ok: false, error: "body" }, 400);
  }

  const name = clean(p.name, 120);
  const phone = clean(p.phone, 20).replace(/[^\d+]/g, "");
  const email = clean(p.email, 160).toLowerCase(); // optional: the form no longer asks for it
  const leadId = clean(p.lead_id, 64) || crypto.randomUUID();
  if (name.length < 3 || !/^\+\d{8,15}$/.test(phone) || (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email))) {
    return json({ ok: false, error: "invalid" }, 400);
  }
  const submitted = new Date(clean(p.submitted_at, 40));

  // Same phone registering again is kept (nothing is dropped) but marked, so it is easy to filter.
  const { count } = await supabase.from("registrations").select("id", { count: "exact", head: true }).eq("phone", phone);

  // The page re-sends until it gets a success reply; the same lead_id is stored only once.
  const { error } = await supabase.from("registrations").upsert({
    lead_id: leadId, name, phone, email, visitor_id: clean(p.visitor_id, 64),
    utm_source: clean(p.utm_source, 100), utm_medium: clean(p.utm_medium, 100),
    utm_campaign: clean(p.utm_campaign, 100), utm_content: clean(p.utm_content, 100),
    utm_term: clean(p.utm_term, 100), click_id: clean(p.click_id, 200),
    referrer: clean(p.referrer, 200), page: clean(p.page, 200),
    submitted_at: isNaN(submitted.getTime()) ? null : submitted.toISOString(),
    is_repeat: (count ?? 0) > 0,
  }, { onConflict: "lead_id", ignoreDuplicates: true });

  if (error) {
    console.error("insert failed", error.message);
    return json({ ok: false, error: "save" }, 500);
  }
  return json({ ok: true });
});
