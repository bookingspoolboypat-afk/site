import "server-only";
import fs from "node:fs";
import path from "node:path";
import { Resend } from "resend";
import { site } from "./site";
import { q } from "./db";

export type Mail = { to: string; subject: string; html: string; text?: string; kind: string; ref?: string; headers?: Record<string, string> };

/** Sends through Resend. With no RESEND_API_KEY (local dev) it writes the email to .data/outbox instead. */
export async function sendMail(m: Mail): Promise<{ id: string; delivered: "resend" | "outbox" }> {
  const key = process.env.RESEND_API_KEY;
  let id: string, delivered: "resend" | "outbox";
  if (key) {
    const resend = new Resend(key);
    const { data, error } = await resend.emails.send({
      from: site.fromEmail,
      to: m.to,
      subject: m.subject,
      html: m.html,
      text: m.text ?? htmlToText(m.html),
      headers: m.headers,
      replyTo: site.supportEmail || undefined,
    });
    if (error) throw new Error(`Resend: ${error.name}: ${error.message}`);
    id = data?.id ?? "unknown";
    delivered = "resend";
  } else {
    const dir = path.join(process.cwd(), ".data", "outbox");
    fs.mkdirSync(dir, { recursive: true });
    id = `${Date.now()}-${m.kind}`;
    fs.writeFileSync(path.join(dir, `${id}.html`), `<!-- to: ${m.to}\nsubject: ${m.subject} -->\n${m.html}`);
    console.log(`[outbox] ${m.kind} → ${m.to}: ${m.subject}  (.data/outbox/${id}.html)`);
    delivered = "outbox";
  }
  await q("INSERT INTO email_log (to_email, kind, ref) VALUES ($1, $2, $3)", [m.to.toLowerCase(), m.kind, m.ref ?? null]).catch(() => {});
  return { id, delivered };
}

export function htmlToText(html: string) {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, "")
    .replace(/<a [^>]*href="([^"]+)"[^>]*>(.*?)<\/a>/gi, "$2 ($1)")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|h\d|li|tr)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export function esc(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Plain, deliverable HTML email shell. No images, no tracking pixels. */
export function layout(body: string, opts: { footer?: string } = {}) {
  return `<!doctype html><html><body style="margin:0;padding:0;background:#f5f7fa;font-family:-apple-system,Segoe UI,Helvetica,Arial,sans-serif;color:#111827;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f5f7fa;padding:24px 12px;"><tr><td align="center">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#ffffff;border-radius:10px;border:1px solid #e5e7eb;">
<tr><td style="padding:20px 28px 0;font-weight:700;font-size:15px;color:#1f3a5f;">${esc(site.name)}</td></tr>
<tr><td style="padding:12px 28px 28px;font-size:16px;line-height:1.55;">${body}</td></tr>
</table>
<p style="max-width:560px;margin:16px auto 0;font-size:12px;line-height:1.5;color:#6b7280;text-align:center;">${opts.footer ?? `${esc(site.name)} · <a href="${site.url}" style="color:#6b7280;">${site.url.replace(/^https?:\/\//, "")}</a>${site.supportEmail ? ` · Questions? Reply to this email.` : ""}`}</p>
</td></tr></table></body></html>`;
}

export const btn = (href: string, text: string) =>
  `<p style="margin:22px 0;"><a href="${href}" style="display:inline-block;background:#1e8a7a;color:#ffffff;text-decoration:none;font-weight:600;padding:12px 22px;border-radius:8px;">${esc(text)}</a></p>`;

export const p = (t: string) => `<p style="margin:0 0 14px;">${t}</p>`;
export const h = (t: string) => `<h1 style="font-size:22px;line-height:1.3;margin:6px 0 16px;color:#111827;">${esc(t)}</h1>`;
export const small = (t: string) => `<p style="margin:14px 0 0;font-size:13px;color:#6b7280;">${t}</p>`;
