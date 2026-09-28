import "server-only";
import type Stripe from "stripe";
import { site, absUrl } from "./site";
import { q, one } from "./db";
import { getProduct, type Product } from "./products";
import { downloadLink } from "./download";
import { sendMail, layout, h, p, btn, small, esc } from "./email";

export type OrderRow = {
  id: string; email: string; product_slug: string; product_name: string; amount_cents: number;
  tax_cents: number; currency: string; country: string | null; status: string; livemode: boolean;
  created_at: string; delivered_at: string | null;
};

/** Idempotently records a paid Checkout Session and emails the download link. */
export async function fulfillCheckoutSession(session: Stripe.Checkout.Session) {
  const email = (session.customer_details?.email ?? session.customer_email ?? "").toLowerCase();
  const slug = session.metadata?.product_slug ?? "";
  const product = getProduct(slug);
  if (!email) throw new Error(`Session ${session.id} has no email`);
  if (!product) throw new Error(`Session ${session.id}: unknown product "${slug}"`);
  if (session.payment_status !== "paid") return { skipped: "unpaid" as const };

  await q(
    `INSERT INTO orders (id, email, product_slug, product_name, amount_cents, tax_cents, currency, country, payment_intent, status, livemode)
     VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,'paid',$10) ON CONFLICT (id) DO NOTHING`,
    [
      session.id, email, product.slug, product.name, session.amount_total ?? 0,
      session.total_details?.amount_tax ?? 0, session.currency ?? "usd",
      session.customer_details?.address?.country ?? null,
      typeof session.payment_intent === "string" ? session.payment_intent : session.payment_intent?.id ?? null,
      session.livemode,
    ],
  );
  const row = await one<OrderRow>("SELECT * FROM orders WHERE id = $1", [session.id]);
  if (row?.delivered_at) return { skipped: "already-delivered" as const };

  await sendPurchaseEmail(email, product, session.id);
  await q("UPDATE orders SET delivered_at = NOW() WHERE id = $1", [session.id]);
  return { delivered: true as const, email, product: product.slug };
}

export async function sendPurchaseEmail(email: string, product: Product, orderId: string) {
  const link = downloadLink(email, product.slug, orderId);
  return sendMail({
    to: email,
    kind: "purchase",
    ref: orderId,
    subject: `Your download: ${product.name}`,
    html: layout(
      h(`Thanks for buying ${product.name}`) +
        p(`Your files are ready. The link below works for ${site.downloadDays} days and downloads a .zip with everything listed on the product page.`) +
        btn(link, `Download ${product.name}`) +
        p(`Lost the link later? Go to <a href="${absUrl("/resend-my-link")}">${esc(site.url.replace(/^https?:\/\//, ""))}/resend-my-link</a>, enter this email address, and a fresh link is sent right away.`) +
        p(`If a formula, file or template doesn't do what you expected, reply to this email. I read every message.`) +
        small(`Order ${esc(orderId.slice(-8))} · Files are licensed for use in your own business, not for resale.`),
    ),
  });
}

export async function sendResendLinksEmail(email: string, orders: OrderRow[]) {
  const items = orders
    .map((o) => {
      const product = getProduct(o.product_slug);
      if (!product) return "";
      return `<li style="margin:0 0 10px;"><a href="${downloadLink(email, o.product_slug, o.id)}" style="color:#1e8a7a;font-weight:600;">${esc(product.name)}</a> <span style="color:#6b7280;font-size:13px;">(bought ${new Date(o.created_at).toLocaleDateString("en-US")})</span></li>`;
    })
    .join("");
  return sendMail({
    to: email,
    kind: "resend",
    subject: `Your ${site.name} download links`,
    html: layout(
      h("Here are your download links") +
        p(`Fresh links for everything you've bought with this email address. Each one works for ${site.downloadDays} days.`) +
        `<ul style="padding-left:20px;">${items}</ul>` +
        p(`Need them again later? <a href="${absUrl("/resend-my-link")}">Resend anytime.</a>`),
    ),
  });
}
