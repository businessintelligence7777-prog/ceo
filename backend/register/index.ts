// Supabase Edge Function: register
// Receives a registration from the landing page, saves it in public.registrations,
// and (when a mail service is configured) emails the registrant a confirmation.
//
// Email is sent only if these function secrets are set in the Supabase dashboard:
//   RESEND_API_KEY  — API key from resend.com
//   EMAIL_FROM      — e.g. "CEO Business School <masterclass@your-domain.com>"
// Without them the row is still saved, with email_status = 'pending'.
import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "jsr:@supabase/supabase-js@2";

// Keep identical to CONFIG in index.html.
const DATE_TEXT = "الاثنين 14 ديسمبر 2026";
const TIME_TEXT = "7:00 مساءً بتوقيت السعودية · 6:00 مساءً بتوقيت مصر";
const EMAIL_SUBJECT = "تم حجز مقعدك في ماستر كلاس القيادة المجاني";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "content-type",
};
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { ...CORS, "Content-Type": "application/json" } });

const clean = (v: unknown, max: number) => String(v ?? "").replace(/[\r\n\t]+/g, " ").trim().slice(0, max);
const esc = (v: string) =>
  v.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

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
  const email = clean(p.email, 160).toLowerCase();
  const leadId = clean(p.lead_id, 64) || crypto.randomUUID();
  if (name.length < 3 || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) || !/^\+\d{8,15}$/.test(phone)) {
    return json({ ok: false, error: "invalid" }, 400);
  }
  const submitted = new Date(clean(p.submitted_at, 40));

  // Has this email registered before? (decides whether to send the confirmation again)
  const { count } = await supabase.from("registrations").select("id", { count: "exact", head: true }).eq("email", email);
  const isRepeat = (count ?? 0) > 0;

  // Save first, so the data is safe whatever happens to the email.
  // The page re-sends until it gets a success reply; the same lead_id is stored only once.
  const { data: inserted, error } = await supabase.from("registrations").upsert({
    lead_id: leadId, name, phone, email,
    utm_source: clean(p.utm_source, 100), utm_medium: clean(p.utm_medium, 100),
    utm_campaign: clean(p.utm_campaign, 100), utm_content: clean(p.utm_content, 100),
    utm_term: clean(p.utm_term, 100), click_id: clean(p.click_id, 200),
    referrer: clean(p.referrer, 200), page: clean(p.page, 200),
    submitted_at: isNaN(submitted.getTime()) ? null : submitted.toISOString(),
    email_status: isRepeat ? "duplicate" : "pending",
  }, { onConflict: "lead_id", ignoreDuplicates: true }).select("id");

  if (error) {
    console.error("insert failed", error.message);
    return json({ ok: false, error: "save" }, 500);
  }
  if (!inserted || inserted.length === 0) return json({ ok: true, duplicate: true });

  if (!isRepeat) {
    const status = await sendConfirmation(name, email);
    if (status !== "pending") {
      await supabase.from("registrations").update({ email_status: status }).eq("id", inserted[0].id);
    }
  }
  return json({ ok: true });
});

async function sendConfirmation(name: string, email: string): Promise<string> {
  const key = Deno.env.get("RESEND_API_KEY"), from = Deno.env.get("EMAIL_FROM");
  if (!key || !from) return "pending";
  const html =
    `<div dir="rtl" lang="ar" style="margin:0;padding:24px 12px;background:#0b1730;font-family:Tahoma,Arial,sans-serif;line-height:1.8;color:#ffffff">` +
    `<div style="max-width:520px;margin:0 auto;background:#13294b;border-radius:16px;padding:28px 24px;text-align:right">` +
    `<p style="margin:0 0 6px;color:#c9a24a;font-size:14px;font-weight:bold">CEO Business School</p>` +
    `<h1 style="margin:0 0 14px;font-size:24px;line-height:1.5;color:#ffffff">تم حجز مقعدك</h1>` +
    `<p style="margin:0 0 16px;font-size:16px;color:#c8d2e0">أهلًا ${esc(name)}، تم تسجيلك في ماستر كلاس القيادة المجاني مع د. هاني عيد عبد المجيد.</p>` +
    `<div style="border:1px solid #c9a24a;border-radius:14px;padding:14px 16px;margin:0 0 16px;font-size:16px;font-weight:bold;color:#ffffff">` +
    `<div>${esc(DATE_TEXT)}</div><div>${esc(TIME_TEXT)}</div><div>أونلاين</div></div>` +
    `<p style="margin:0;font-size:15px;color:#c8d2e0">انتظر لينك المحاضرة على الإيميل أو الواتساب.</p></div>` +
    `<p style="max-width:520px;margin:14px auto 0;font-size:12px;color:#c8d2e0;text-align:center">وصلتك هذه الرسالة لأنك سجلت في ماستر كلاس القيادة المجاني.</p></div>`;
  const text = `أهلًا ${name}،\n\nتم حجز مقعدك في ماستر كلاس القيادة المجاني مع د. هاني عيد عبد المجيد.\n\n` +
    `${DATE_TEXT}\n${TIME_TEXT}\nأونلاين\n\nانتظر لينك المحاضرة على الإيميل أو الواتساب.\n\nCEO Business School`;
  try {
    const r = await fetch("https://api.resend.com/emails", {
      method: "POST",
      headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
      body: JSON.stringify({ from, to: [email], subject: EMAIL_SUBJECT, html, text }),
    });
    if (r.ok) return "sent";
    return "failed: " + (await r.text()).slice(0, 150);
  } catch (err) {
    return "failed: " + String(err).slice(0, 150);
  }
}
