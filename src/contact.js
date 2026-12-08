// POST /api/contact (called from src/worker.js)
// Sends Connect-form messages through SEND IT's Microsoft 365 from web@senditleaders.com.
// The Microsoft app is limited by Exchange (RBAC for Applications) to sending from that one mailbox.
//
// Settings are Worker secrets (Cloudflare > Workers & Pages > senditleaders > Settings > Variables and Secrets),
// never in this file:
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET (secret)
//   CONTACT_SENDER_ID  - object id of the web@ mailbox
//   CONTACT_TO         - comma-separated, e.g. info@senditleaders.com
//   CONTACT_CC         - comma-separated, e.g. Casey@senditleaders.com

const REASONS = ['Speaking & Teaching Inquiry', 'Counseling & Consolation', 'Revitalization Evaluation', 'General Inquiry'];
let cachedToken = null; // { value, expires }

const json = (body, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' } });

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const clean = (s, max) => String(s ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
const list = (s) => String(s || '').split(',').map((a) => a.trim()).filter(Boolean).map((address) => ({ emailAddress: { address } }));

async function getToken(env) {
  if (cachedToken && cachedToken.expires > Date.now() + 60_000) return cachedToken.value;
  const res = await fetch(`https://login.microsoftonline.com/${env.MS_TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: env.MS_CLIENT_ID,
      client_secret: env.MS_CLIENT_SECRET,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials',
    }),
  });
  if (!res.ok) throw new Error(`token ${res.status}`);
  const t = await res.json();
  cachedToken = { value: t.access_token, expires: Date.now() + t.expires_in * 1000 };
  return cachedToken.value;
}

export async function handleContact(request, env) {
  let d;
  try {
    d = await request.json();
  } catch {
    return json({ ok: false, error: 'Invalid request.' }, 400);
  }

  // Spam traps: a hidden field people never fill in, and a minimum time on the page.
  if (clean(d.website, 200)) return json({ ok: true });
  const started = Number(d.started) || 0;
  if (started && Date.now() - started < 3000) return json({ ok: true });

  const first = clean(d.firstName, 80);
  const last = clean(d.lastName, 80);
  const email = clean(d.email, 200);
  const reason = REASONS.includes(d.reason) ? d.reason : 'General Inquiry';
  const message = clean(d.message, 5000);

  if (!first || !last || !message) return json({ ok: false, error: 'Please fill in every field.' }, 400);
  if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]{2,}$/.test(email)) return json({ ok: false, error: 'Please enter a valid email address.' }, 400);

  const name = `${first} ${last}`;
  const html = `
    <div style="font-family:Arial,Helvetica,sans-serif;color:#1e293b;max-width:640px">
      <div style="border-left:4px solid #C5A059;padding:4px 0 4px 14px;margin-bottom:18px">
        <div style="font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#C5A059;font-weight:bold">senditleaders.com &middot; Connect form</div>
        <div style="font-size:20px;font-weight:bold;color:#002147">${esc(reason)}</div>
      </div>
      <table cellpadding="6" style="border-collapse:collapse;font-size:14px">
        <tr><td style="color:#64748b;width:110px">From</td><td><strong>${esc(name)}</strong></td></tr>
        <tr><td style="color:#64748b">Email</td><td><a href="mailto:${esc(email)}">${esc(email)}</a></td></tr>
        <tr><td style="color:#64748b">Reason</td><td>${esc(reason)}</td></tr>
      </table>
      <div style="margin-top:14px;padding:16px;background:#f8fafc;border:1px solid #e2e8f0;white-space:pre-wrap;font-size:14px;line-height:1.6">${esc(message)}</div>
      <p style="font-size:12px;color:#64748b;margin-top:16px">Click Reply to answer ${esc(first)} directly.</p>
    </div>`;

  try {
    const token = await getToken(env);
    const res = await fetch(`https://graph.microsoft.com/v1.0/users/${env.CONTACT_SENDER_ID}/sendMail`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        message: {
          subject: `Website message: ${reason} - ${name}`,
          body: { contentType: 'HTML', content: html },
          toRecipients: list(env.CONTACT_TO),
          ccRecipients: list(env.CONTACT_CC),
          replyTo: [{ emailAddress: { address: email, name } }],
        },
        saveToSentItems: true,
      }),
    });
    if (res.status !== 202) throw new Error(`sendMail ${res.status} ${(await res.text()).slice(0, 300)}`);
    return json({ ok: true });
  } catch (err) {
    console.log('contact form error:', err.message);
    return json({ ok: false, error: 'We could not send your message right now. Please email info@senditleaders.com.' }, 502);
  }
}
