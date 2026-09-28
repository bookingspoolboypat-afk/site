/**
 * End-to-end test purchase against a running local site, in Stripe TEST mode:
 *   1. starts checkout for a product through /api/checkout
 *   2. pays on the real Stripe Checkout page with the 4242 test card (headless browser)
 *   3. fetches the completed session from Stripe and delivers a signed
 *      checkout.session.completed event to /api/webhooks/stripe (what Stripe's servers
 *      would do in production), which records the order and emails the download link.
 *
 *   node scripts/test-purchase.mjs --email you@example.com [--slug price-increase-letter-rate-review-kit] [--base http://localhost:3000]
 * Needs STRIPE_SECRET_KEY (sk_test_...) and STRIPE_WEBHOOK_SECRET in the environment (.env.local is read).
 */
import fs from "node:fs";
import Stripe from "stripe";
import { chromium } from "playwright";

for (const line of fs.existsSync(".env.local") ? fs.readFileSync(".env.local", "utf8").split("\n") : []) {
  const m = line.match(/^\s*([A-Z_]+)\s*=\s*"?([^"#]*)"?\s*$/);
  if (m && !process.env[m[1]]) process.env[m[1]] = m[2].trim();
}
const arg = (k, d) => (process.argv.includes(k) ? process.argv[process.argv.indexOf(k) + 1] : d);
const base = arg("--base", "http://localhost:3000");
const slug = arg("--slug", "price-increase-letter-rate-review-kit");
const email = arg("--email");
if (!email) throw new Error("--email is required");
if (!process.env.STRIPE_SECRET_KEY?.startsWith("sk_test_")) throw new Error("STRIPE_SECRET_KEY must be a TEST key for this script");
if (!process.env.STRIPE_WEBHOOK_SECRET) throw new Error("STRIPE_WEBHOOK_SECRET must be set (any value works locally; the site and this script must agree)");

const stripe = new Stripe(process.env.STRIPE_SECRET_KEY);

console.log(`1. Creating checkout for ${slug}…`);
const r = await fetch(`${base}/api/checkout`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ slug, email }) });
const { url, error } = await r.json();
if (!url) throw new Error(`checkout failed: ${error}`);
console.log(`   ${url.slice(0, 60)}…`);

console.log("2. Paying with the 4242 test card…");
const browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || undefined });
const page = await browser.newPage({ viewport: { width: 1200, height: 900 } });
await page.goto(url, { waitUntil: "networkidle" });
const fill = async (sel, v) => { const el = page.locator(sel).first(); if (await el.count()) { await el.fill(v); return true; } return false; };
await fill("#email", email);
await fill("#cardNumber", "4242424242424242");
await fill("#cardExpiry", "12 / 34");
await fill("#cardCvc", "123");
await fill("#billingName", "Test Buyer");
const country = page.locator("#billingCountry").first();
if (await country.count()) await country.selectOption("US").catch(() => {});
await fill("#billingPostalCode", "85226");
await fill("#billingAddressLine1", "2210 Industrial Pkwy");
await fill("#billingLocality", "Chandler");
const state = page.locator("#billingAdministrativeArea").first();
if (await state.count()) await state.selectOption("AZ").catch(() => {});
const consent = page.locator('input[type="checkbox"]');
for (let i = 0; i < (await consent.count()); i++) { const c = consent.nth(i); if (!(await c.isChecked())) await c.check().catch(() => {}); }
await page.screenshot({ path: ".data/test-purchase-before.png" });
await page.locator('button[type="submit"], .SubmitButton').first().click();
await page.waitForURL(/thank-you\?session_id=/, { timeout: 90_000 }).catch(async () => {
  await page.screenshot({ path: ".data/test-purchase-error.png" });
  throw new Error("Did not reach the thank-you page; see .data/test-purchase-error.png");
});
const sessionId = new URL(page.url()).searchParams.get("session_id");
await page.screenshot({ path: ".data/test-purchase-thankyou.png", fullPage: true });
await browser.close();
console.log(`   Paid. Session ${sessionId}`);

console.log("3. Delivering the webhook event to the local site…");
const session = await stripe.checkout.sessions.retrieve(sessionId);
const payload = JSON.stringify({
  id: `evt_test_${Date.now()}`, object: "event", api_version: "2025-01-27.acacia", created: Math.floor(Date.now() / 1000),
  type: "checkout.session.completed", livemode: false, pending_webhooks: 1, request: { id: null, idempotency_key: null },
  data: { object: session },
});
const sig = stripe.webhooks.generateTestHeaderString({ payload, secret: process.env.STRIPE_WEBHOOK_SECRET });
const w = await fetch(`${base}/api/webhooks/stripe`, { method: "POST", headers: { "content-type": "application/json", "stripe-signature": sig }, body: payload });
console.log(`   webhook → ${w.status} ${await w.text()}`);
console.log(`\nDone. Amount ${(session.amount_total / 100).toFixed(2)} ${session.currency.toUpperCase()} (tax ${(session.total_details?.amount_tax ?? 0) / 100}). Check ${email} for "Your download" (or .data/outbox if RESEND_API_KEY is unset).`);
