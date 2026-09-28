import "server-only";
import { site, absUrl } from "./site";
import { q } from "./db";
import { sendMail, layout, h, p, esc, small } from "./email";
import { getAllPosts } from "./blog";

const money = (cents: number) => `$${(cents / 100).toFixed(2)}`;

export async function buildWeeklyReport() {
  const [sales] = await q<{ n: number; gross: number; tax: number; refunds: number }>(
    `SELECT COUNT(*) FILTER (WHERE status='paid')::int AS n,
            COALESCE(SUM(amount_cents - tax_cents) FILTER (WHERE status='paid'),0)::int AS gross,
            COALESCE(SUM(tax_cents) FILTER (WHERE status='paid'),0)::int AS tax,
            COUNT(*) FILTER (WHERE status='refunded')::int AS refunds
     FROM orders WHERE created_at > NOW() - INTERVAL '7 days'`);
  const [prev] = await q<{ n: number; gross: number }>(
    `SELECT COUNT(*)::int AS n, COALESCE(SUM(amount_cents - tax_cents),0)::int AS gross FROM orders
     WHERE status='paid' AND created_at BETWEEN NOW() - INTERVAL '14 days' AND NOW() - INTERVAL '7 days'`);
  const byProduct = await q<{ product_name: string; n: number; gross: number }>(
    `SELECT product_name, COUNT(*)::int AS n, SUM(amount_cents - tax_cents)::int AS gross FROM orders
     WHERE status='paid' AND created_at > NOW() - INTERVAL '7 days' GROUP BY product_name ORDER BY gross DESC`);
  const [subs] = await q<{ new_subs: number; total: number; unsubs: number }>(
    `SELECT COUNT(*) FILTER (WHERE created_at > NOW() - INTERVAL '7 days')::int AS new_subs,
            COUNT(*) FILTER (WHERE status='active')::int AS total,
            COUNT(*) FILTER (WHERE status='unsubscribed' AND updated_at > NOW() - INTERVAL '7 days')::int AS unsubs
     FROM subscribers`);
  const [views] = await q<{ total: number }>(
    `SELECT COALESCE(SUM(count),0)::int AS total FROM pageviews WHERE day > CURRENT_DATE - 7`);
  const [prevViews] = await q<{ total: number }>(
    `SELECT COALESCE(SUM(count),0)::int AS total FROM pageviews WHERE day BETWEEN CURRENT_DATE - 14 AND CURRENT_DATE - 7`);
  const topPages = await q<{ path: string; views: number }>(
    `SELECT path, SUM(count)::int AS views FROM pageviews WHERE day > CURRENT_DATE - 7 GROUP BY path ORDER BY views DESC LIMIT 10`);
  const errors = await q<{ source: string; n: number; last: string }>(
    `SELECT source, COUNT(*)::int AS n, MAX(message) AS last FROM events WHERE level='error' AND created_at > NOW() - INTERVAL '7 days' GROUP BY source ORDER BY n DESC`);
  const emails = await q<{ kind: string; n: number }>(
    `SELECT kind, COUNT(*)::int AS n FROM email_log WHERE created_at > NOW() - INTERVAL '7 days' GROUP BY kind ORDER BY n DESC`);
  const posts = getAllPosts().filter((x) => Date.now() - new Date(x.date).getTime() < 8 * 86400e3);
  return { sales, prev, byProduct, subs, views, prevViews, topPages, errors, emails, posts };
}

export async function sendWeeklyReport() {
  if (!site.ownerEmail) throw new Error("OWNER_EMAIL is not set");
  const r = await buildWeeklyReport();
  const delta = (a: number, b: number) => (b === 0 ? "" : ` <span style="color:#6b7280;font-size:13px;">(last week ${b})</span>`);
  const table = (rows: string[][]) =>
    `<table style="width:100%;border-collapse:collapse;font-size:14px;margin:0 0 16px;">${rows
      .map((r, i) => `<tr>${r.map((c) => `<td style="padding:6px 8px;border-bottom:1px solid #e5e7eb;${i === 0 ? "font-weight:600;background:#f3f4f6;" : ""}">${c}</td>`).join("")}</tr>`)
      .join("")}</table>`;
  const html = layout(
    h(`Weekly report · ${new Date().toLocaleDateString("en-US", { month: "short", day: "numeric" })}`) +
      `<h2 style="font-size:16px;margin:18px 0 8px;">Sales</h2>` +
      p(`<b>${r.sales.n} sales, ${money(r.sales.gross)}</b> before tax${delta(r.sales.n, r.prev.n)}. Tax collected ${money(r.sales.tax)}. Refunds: ${r.sales.refunds}.`) +
      (r.byProduct.length ? table([["Product", "Sales", "Revenue"], ...r.byProduct.map((x) => [esc(x.product_name), String(x.n), money(x.gross)])]) : "") +
      `<h2 style="font-size:16px;margin:18px 0 8px;">Traffic</h2>` +
      p(`<b>${r.views.total} page views</b>${delta(r.views.total, r.prevViews.total)}.`) +
      (r.topPages.length ? table([["Page", "Views"], ...r.topPages.map((x) => [`<a href="${absUrl(x.path)}" style="color:#1e8a7a;">${esc(x.path)}</a>`, String(x.views)])]) : "") +
      `<h2 style="font-size:16px;margin:18px 0 8px;">Email list</h2>` +
      p(`${r.subs.new_subs} new subscribers, ${r.subs.unsubs} unsubscribed, <b>${r.subs.total} active</b>. Emails sent: ${r.emails.map((e) => `${e.kind} ${e.n}`).join(", ") || "none"}.`) +
      `<h2 style="font-size:16px;margin:18px 0 8px;">Blog</h2>` +
      (r.posts.length ? `<ul style="padding-left:20px;">${r.posts.map((x) => `<li><a href="${absUrl(`/blog/${x.slug}`)}" style="color:#1e8a7a;">${esc(x.title)}</a></li>`).join("")}</ul>` : p("No new posts this week. Check the GitHub Action if that's unexpected.")) +
      `<h2 style="font-size:16px;margin:18px 0 8px;">Errors</h2>` +
      (r.errors.length ? table([["Source", "Count", "Last message"], ...r.errors.map((x) => [esc(x.source), String(x.n), esc(x.last)])]) : p("None. ")) +
      small(`Sent by the Monday cron. Money figures exclude Stripe fees.`),
  );
  await sendMail({ to: site.ownerEmail, kind: "weekly-report", subject: `${site.name} weekly: ${r.sales.n} sales, ${money(r.sales.gross)}, ${r.views.total} views`, html });
  return r;
}
