// Supabase Edge Function: track
// Saves one step of a visitor's behaviour on the landing page in public.events.
// When the step is the WhatsApp button, it also stamps the matching registration.
import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "jsr:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "content-type",
};
const EVENTS = new Set([
  "page_view", "section_seen", "cta_click", "form_start", "form_error",
  "registered", "wa_click", "modal_close", "page_leave",
]);
const clean = (v: unknown, max: number) => String(v ?? "").replace(/[\r\n\t]+/g, " ").trim().slice(0, max);

const supabase = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, {
  auth: { persistSession: false },
});

Deno.serve(async (req: Request) => {
  if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: CORS });
  if (req.method !== "POST") return new Response(null, { status: 405, headers: CORS });

  let p: Record<string, string> = {};
  try {
    p = Object.fromEntries(new URLSearchParams(await req.text()));
  } catch (_) {
    return new Response(null, { status: 400, headers: CORS });
  }

  const visitorId = clean(p.visitor_id, 64);
  const event = clean(p.event, 30);
  if (!visitorId || !EVENTS.has(event)) return new Response(null, { status: 400, headers: CORS });

  const leadId = clean(p.lead_id, 64);
  const seconds = Math.max(0, Math.min(86400, parseInt(p.seconds, 10) || 0));

  const { error } = await supabase.from("events").insert({
    visitor_id: visitorId, lead_id: leadId, event, detail: clean(p.detail, 120), seconds,
    utm_source: clean(p.utm_source, 100), utm_campaign: clean(p.utm_campaign, 100),
    utm_content: clean(p.utm_content, 100), device: clean(p.device, 20),
  });
  if (error) {
    console.error("event insert failed", error.message);
    return new Response(null, { status: 500, headers: CORS });
  }

  if (event === "wa_click" && leadId) {
    await supabase.from("registrations").update({ whatsapp_clicked_at: new Date().toISOString() })
      .eq("lead_id", leadId).is("whatsapp_clicked_at", null);
  }
  return new Response(null, { status: 204, headers: CORS });
});
