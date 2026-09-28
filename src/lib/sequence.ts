import "server-only";
import { site, absUrl } from "./site";
import { q } from "./db";
import { getProduct, getFreeProduct } from "./products";
import { signToken } from "./tokens";
import { downloadLink } from "./download";
import { sendMail, layout, h, p, btn, small, esc } from "./email";
import { randomToken } from "./tokens";

/** Days after signup each step goes out. Step 0 (the free download) goes out immediately. */
export const STEP_DELAYS_DAYS = [1, 3, 5, 8, 12];

function unsubUrl(token: string) {
  return absUrl(`/api/unsubscribe?t=${token}`);
}
function productLink(slug: string, utm: string) {
  return absUrl(`/products/${slug}?utm_source=email&utm_medium=welcome&utm_campaign=${utm}`);
}
const shop = (utm: string) => absUrl(`/?utm_source=email&utm_medium=welcome&utm_campaign=${utm}`);

type Step = { subject: string; html: (u: string) => string };

/** The 5-email welcome sequence. Written in the owner's voice; each one sells one product. */
export const STEPS: Step[] = [
  {
    subject: "The pricing mistake that cost me a whole route",
    html: (u) =>
      h("I underpriced 40 pools for two years") +
      p(`When I started my pool route I priced by looking at what the other guy charged and knocking ten bucks off. It worked, in the sense that I got customers. It didn't work in the sense that I was paying myself about $14 an hour once chemicals, fuel and drive time came out.`) +
      p(`The fix wasn't a big rate hike. It was knowing my <b>real cost per stop</b>: fully loaded labor per minute, chemical cost by pool size, overhead spread across the route, and drive time between stops. Once I had that number, pricing became math instead of guessing, and the "expensive" customers turned out to be the ones I should have kept.`) +
      p(`I turned that spreadsheet into the <b>Pool Service Pricing Calculator</b>. Type in your wage, chemical prices, overhead and target margin, and it gives you a per-visit and monthly price for every pool size and service level. There's also a route-density grid that shows what tight routes are worth. It's the tool I wish I'd had in year one.`) +
      btn(productLink("pool-service-pricing-calculator", "w1"), "See the Pricing Calculator ($29)") +
      p(`Not a pool company? The same logic is in the free cheat sheet you already have, and the <a href="${productLink("job-costing-profit-tracker", "w1")}">Job Costing & Profit Tracker</a> works for any trade.`) +
      small(`You're getting this because you downloaded the pricing cheat sheet. <a href="${u}" style="color:#6b7280;">Unsubscribe</a>.`),
  },
  {
    subject: "Stop writing estimates in the Notes app",
    html: (u) =>
      h("A clean estimate closes more jobs than a lower price") +
      p(`Customers don't compare your price to the other guy's price. They compare how each of you <i>showed up</i>. A typed estimate with your license number, line items, a valid-until date and clear terms reads like a business. A text message with a number reads like a favor.`) +
      p(`The <b>Estimate & Invoice Template Pack</b> is a spreadsheet that fills itself in: pick services from your price list, quantities and tax calculate, the estimate prints on one page, and the same file turns into an invoice with due dates and an aging report so you know who owes you. Word versions are included for people who prefer them, plus a one-page terms insert for the back.`) +
      btn(productLink("estimate-invoice-template-pack", "w2"), "Get the Estimate & Invoice Pack ($19)") +
      p(`Tip that has nothing to do with the template: send the estimate within an hour of the visit. Speed is the cheapest way to raise your close rate.`) +
      small(`<a href="${u}" style="color:#6b7280;">Unsubscribe</a>`),
  },
  {
    subject: "The six things your service agreement has to say",
    html: (u) =>
      h("If it isn't written down, you'll end up eating it") +
      p(`Every operator I know has a story: the green pool they got blamed for after two weeks of no gate access, the lawn customer who "never agreed" to the rate change, the cleaning client who cancelled the morning of. A one-page agreement fixes almost all of it. It needs six things: what's included per visit, what isn't, access and pets, weather and missed visits, how and when rates change, and how either side cancels.`) +
      p(`The <b>Service Agreement Templates</b> pack has recurring-service agreements for pool, lawn, cleaning and pest control, a one-time job agreement for pressure washing and projects, a change/cancellation form and a customer intake form. Plain English, editable in Word, with a short guide on how to roll them out to existing customers without drama.`) +
      btn(productLink("service-agreement-templates", "w3"), "See the Agreement Templates ($24)") +
      p(`They're templates, not legal advice. Have a local attorney read them once; it's a cheap hour.`) +
      small(`<a href="${u}" style="color:#6b7280;">Unsubscribe</a>`),
  },
  {
    subject: "Tight routes are the best raise you'll ever get",
    html: (u) =>
      h("Ten minutes of windshield time, 14 times a day") +
      p(`Here's a number that changed how I sell: at 14 stops a day, cutting the average drive between stops from 12 minutes to 7 gives you back over an hour. That's two more stops, or getting home before dark. Most operators know this in their gut but can't see it, because customers are scattered across a notes app, a calendar and a head full of gate codes.`) +
      p(`The <b>Route Planner & Weekly Schedule</b> puts every customer in one list with zone, day, tech and time on site, then shows a weekly board with hours vs. capacity for each tech, printable day sheets, and a zone summary that makes cross-town routes obvious. It's a spreadsheet, so it costs nothing per month and works in Google Sheets on your phone.`) +
      btn(productLink("route-planner-weekly-schedule", "w4"), "Get the Route Planner ($19)") +
      p(`Pairs well with the <a href="${productLink("price-increase-letter-rate-review-kit", "w4")}">Rate Review Kit</a>: once you can see which stops are out of the way, you can price them like it.`) +
      small(`<a href="${u}" style="color:#6b7280;">Unsubscribe</a>`),
  },
  {
    subject: "What to buy first (and what to skip)",
    html: (u) =>
      h("A short, honest guide to the tools") +
      p(`Last email in this series. Here's what I'd buy in order, depending on where you are:`) +
      `<ul style="padding-left:20px;margin:0 0 14px;">
<li style="margin:0 0 8px;"><b>Just starting:</b> <a href="${productLink("home-service-startup-checklist-launch-planner", "w5")}">Startup Checklist & 90-Day Planner</a>, then the <a href="${productLink("estimate-invoice-template-pack", "w5")}">Estimate & Invoice Pack</a>.</li>
<li style="margin:0 0 8px;"><b>Busy but not profitable:</b> the <a href="${productLink("pool-service-pricing-calculator", "w5")}">Pricing Calculator</a> (pool) or <a href="${productLink("job-costing-profit-tracker", "w5")}">Job Costing Tracker</a> (everyone else), then the <a href="${productLink("price-increase-letter-rate-review-kit", "w5")}">Rate Review Kit</a> to fix the accounts it flags.</li>
<li style="margin:0 0 8px;"><b>Hiring your first tech:</b> <a href="${productLink("field-tech-hiring-kit", "w5")}">Field Tech Hiring Kit</a> and the <a href="${productLink("route-planner-weekly-schedule", "w5")}">Route Planner</a> so you can hand off a route.</li>
<li style="margin:0 0 8px;"><b>Getting complaints:</b> <a href="${productLink("service-agreement-templates", "w5")}">Service Agreements</a> and the <a href="${productLink("customer-onboarding-welcome-kit", "w5")}">Onboarding & Welcome Kit</a>.</li>
</ul>` +
      p(`Everything is one payment, no subscription, and you get a fresh download link any time. If you buy something and it doesn't earn its price back on the first job, reply and I'll refund it.`) +
      btn(shop("w5"), "Browse all the tools") +
      (process.env.WELCOME_PROMO_CODE ? p(`Code <b>${esc(process.env.WELCOME_PROMO_CODE)}</b> at checkout takes 10% off this week.`) : "") +
      p(`Thanks for reading. Blog posts keep coming twice a week, but no more sales emails from this sequence.`) +
      small(`<a href="${u}" style="color:#6b7280;">Unsubscribe</a>`),
  },
];

export async function subscribe(email: string, source: string) {
  email = email.trim().toLowerCase();
  const token = randomToken();
  const rows = await q<{ id: number; step: number; status: string; token: string }>(
    `INSERT INTO subscribers (email, source, token, step, next_send_at)
     VALUES ($1, $2, $3, 0, NOW() + ($4 || ' days')::interval)
     ON CONFLICT (email) DO UPDATE SET updated_at = NOW(), status = 'active',
       next_send_at = COALESCE(subscribers.next_send_at, NOW() + ($4 || ' days')::interval)
     RETURNING id, step, status, token`,
    [email, source, token, String(STEP_DELAYS_DAYS[0])],
  );
  const sub = rows[0];
  await sendLeadMagnet(email, sub.token);
  return sub;
}

export async function sendLeadMagnet(email: string, token: string) {
  const free = getFreeProduct();
  if (!free) throw new Error("No free product (frontmatter free: true) exists");
  const link = downloadLink(email, free.slug, `free-${token.slice(0, 8)}`, 30);
  return sendMail({
    to: email,
    kind: "lead-magnet",
    subject: `Your free download: ${free.name.replace(/\s*\(Free\)\s*$/i, "")}`,
    html: layout(
      h("Here's your pricing cheat sheet") +
        p(`Three pages: the pricing formula with worked examples, 2026 ballpark price ranges by service, and the seven mistakes that keep new operators underpaid.`) +
        btn(link, "Download the cheat sheet (PDF)") +
        p(`Over the next couple of weeks I'll send five short emails with the things I learned running a pool route: pricing, estimates, agreements and routing. Each one mentions a tool I built for it. No spam, and you can stop any time.`) +
        small(`<a href="${unsubUrl(token)}" style="color:#6b7280;">Unsubscribe</a>`),
    ),
    headers: { "List-Unsubscribe": `<${unsubUrl(token)}>` },
  });
}

/** Sends every due step. Called by the daily cron. Returns counts for the report. */
export async function runSequence() {
  const due = await q<{ id: number; email: string; step: number; token: string }>(
    `SELECT id, email, step, token FROM subscribers
     WHERE status = 'active' AND next_send_at IS NOT NULL AND next_send_at <= NOW() AND step < $1
     ORDER BY next_send_at LIMIT 200`,
    [STEPS.length],
  );
  let sent = 0;
  const errors: string[] = [];
  for (const s of due) {
    const step = STEPS[s.step];
    try {
      await sendMail({
        to: s.email,
        kind: `welcome-${s.step + 1}`,
        subject: step.subject,
        html: layout(step.html(unsubUrl(s.token))),
        headers: { "List-Unsubscribe": `<${unsubUrl(s.token)}>` },
      });
      const nextStep = s.step + 1;
      const gap = nextStep < STEPS.length ? STEP_DELAYS_DAYS[nextStep] - STEP_DELAYS_DAYS[s.step] : null;
      await q(
        `UPDATE subscribers SET step = $2, next_send_at = ${gap === null ? "NULL" : `NOW() + ($3 || ' days')::interval`}, updated_at = NOW() WHERE id = $1`,
        gap === null ? [s.id, nextStep] : [s.id, nextStep, String(gap)],
      );
      sent++;
    } catch (e) {
      errors.push(`${s.email}: ${e instanceof Error ? e.message : e}`);
    }
  }
  return { due: due.length, sent, errors };
}

export function previewToken(email: string) {
  return signToken({ e: email }, 3600);
}

export async function unsubscribe(token: string) {
  const rows = await q("UPDATE subscribers SET status = 'unsubscribed', next_send_at = NULL, updated_at = NOW() WHERE token = $1 RETURNING email", [token]);
  return rows.length > 0;
}

export function getProductName(slug: string) {
  return getProduct(slug)?.name ?? slug;
}
export { site };
