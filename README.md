# Route Ready — automated digital product store

Templates, calculators and checklists for home-service business owners (pool, lawn, cleaning,
pressure washing, pest control). Next.js on Vercel, Stripe Checkout with Stripe Tax, Resend for
email, Postgres for records, a GitHub Action that writes the blog with the Claude API.

This README is the operations manual. If something breaks, start at **When something breaks**.

## How the store runs (the whole loop)

```
products/<slug>/  ──►  site pages, checkout, download zip, previews, Etsy/Gumroad listings
       │
Buyer clicks Buy ──► /api/checkout ──► Stripe Checkout (tax calculated by Stripe)
       │
Stripe webhook checkout.session.completed ──► /api/webhooks/stripe
       │                                          ├── order saved to Postgres
       │                                          └── Resend emails a signed link (7 days)
       │
Link ──► /api/download/<token> ──► zip of products/<slug>/files + LICENSE.txt
Lost link ──► /resend-my-link ──► fresh links for every purchase under that email

Free cheat sheet signup ──► /api/subscribe ──► lead magnet email
Daily cron  /api/cron/sequence       ──► 5-email welcome series (days 1, 3, 5, 8, 12)
Monday cron /api/cron/weekly-report  ──► sales, traffic, top pages, subscribers, errors → OWNER_EMAIL
Mon & Thu   GitHub Action blog.yml   ──► Claude writes a post for the next keyword, commits, Vercel deploys
Any failure in a webhook or cron     ──► alert email to OWNER_EMAIL (max one per source per hour)
```

No accounts, no logins, no admin panel. Records live in Postgres; Stripe's dashboard is the
source of truth for money.

## Adding a product (drop a folder)

1. Create `products/<slug>/` with:
   - `product.md` — copy any existing one. Frontmatter holds name, tagline, price, category,
     formats, industries, features, includes, faq, keywords, order. The body is the sales copy.
   - `files/` — the deliverables (xlsx, docx, pdf, zip). Everything in here is zipped for the buyer.
   - optionally `build.py` if the files are generated (see existing products; use `products/_build/helpers.py`).
2. Push to `main`. The **Generate product previews and listings** action renders `preview.png`,
   `listing-etsy.png`, `listing-gumroad.png`, `listing-etsy.md` and `listing-gumroad.md` and commits them.
   Vercel deploys. The product is live with checkout, delivery, sitemap, structured data and OG image.
3. Optional: add a line to `content/keywords.json` so the blog writes about it.

To generate previews locally instead: `npm run products` (needs LibreOffice, `pip install openpyxl pymupdf`).
To set the preview screenshot: add `previewFile: Name.xlsx` and/or `previewSheet: Sheet Name` to the frontmatter.
To retire a product: `active: false` in its frontmatter (past buyers can still download it).
To change a price: edit `price:`; checkout reads it live. Stripe needs nothing configured per product.

The full folder contract is in `products/README.md`.

## Local development

```bash
npm install
cp .env.example .env.local     # fill in what you have; nothing is required to run locally
npm run dev                    # http://localhost:3000
```

With no `DATABASE_URL` the site uses an embedded Postgres (PGlite) in `.data/`. With no
`RESEND_API_KEY` every email is written to `.data/outbox/*.html` instead of sent. With no Stripe
key the Buy button shows "Checkout is not configured yet". So the whole site runs with zero keys.

Useful commands:

| Command | What it does |
|---|---|
| `npm run dev` / `npm run build` | develop / production build |
| `npm run typecheck` | TypeScript check |
| `npm run products` | previews + listings for products missing them (`npx tsx scripts/previews.ts --force` redoes all) |
| `npm run products:build` | re-run every `products/*/build.py` |
| `products/_build/check_xlsx.sh file.xlsx` | recalculates a workbook in LibreOffice and lists formula errors |
| `npm run post -- --dry-run` | write a blog post with Claude and print it without saving (needs `ANTHROPIC_API_KEY`) |
| `curl -H "Authorization: Bearer $CRON_SECRET" localhost:3000/api/cron/weekly-report` | send the weekly report now |
| `curl -H "Authorization: Bearer $CRON_SECRET" localhost:3000/api/cron/sequence` | send due welcome emails now |
| `curl localhost:3000/api/health` | which services are configured, DB reachable, product count |

## Environment variables

See `.env.example`. Set the same values in Vercel → Project → Settings → Environment Variables.

| Variable | Where it comes from |
|---|---|
| `NEXT_PUBLIC_SITE_URL` | your live URL, e.g. `https://routeready.co` (used in emails, sitemap, OG images) |
| `NEXT_PUBLIC_SITE_NAME`, `NEXT_PUBLIC_LEGAL_NAME`, `NEXT_PUBLIC_LEGAL_STATE` | branding and the legal pages |
| `OWNER_EMAIL` | you: weekly reports and alerts |
| `SUPPORT_EMAIL` | shown on the site; reply-to on every email (defaults to OWNER_EMAIL) |
| `EMAIL_FROM` | `Route Ready <hello@yourdomain.com>`; the domain must be verified in Resend |
| `DOWNLOAD_SECRET` | random string; signs download links. Changing it invalidates old links (buyers can re-send) |
| `CRON_SECRET` | random string; Vercel sends it with cron calls |
| `STRIPE_SECRET_KEY` | Stripe → Developers → API keys (`sk_test_` first, `sk_live_` to go live) |
| `STRIPE_WEBHOOK_SECRET` | Stripe → Developers → Webhooks → your endpoint → Signing secret |
| `RESEND_API_KEY` | Resend → API keys |
| `DATABASE_URL` | Vercel → Storage → Create → Neon Postgres (it sets this for you) |
| `WELCOME_PROMO_CODE` | optional promo code (create it in Stripe) mentioned in welcome email 5 |
| `ANTHROPIC_API_KEY` | GitHub → repo → Settings → Secrets → Actions (only the blog action uses it) |

Generate secrets with `openssl rand -base64 32`.

## One-time setup checklist

1. **GitHub**: this repo on `main`. Add the Actions secret `ANTHROPIC_API_KEY`. Optionally the Actions
   variable `NEXT_PUBLIC_SITE_NAME`.
2. **Vercel**: import the repo. Add the env vars above. Storage → add Neon Postgres (free) so `DATABASE_URL`
   exists. Crons in `vercel.json` are picked up automatically (Hobby allows daily crons; Pro allows more and
   is the plan that permits commercial use). Add your domain.
3. **Resend**: add and verify your domain (DNS records), create an API key, set `EMAIL_FROM` to an address on
   that domain.
4. **Stripe**: turn on Stripe Tax (Settings → Tax) and add your tax registration(s). Create a webhook endpoint
   `https://<your-domain>/api/webhooks/stripe` with events `checkout.session.completed`,
   `checkout.session.async_payment_succeeded`, `checkout.session.async_payment_failed`, `charge.refunded`.
   Copy the signing secret to `STRIPE_WEBHOOK_SECRET`. Do this once in test mode and once in live mode
   (they have separate keys and webhook secrets).
5. **Go live**: swap `STRIPE_SECRET_KEY` and `STRIPE_WEBHOOK_SECRET` to live values in Vercel, redeploy,
   buy the cheapest product yourself, refund it in Stripe.
6. **Search**: add the site to Google Search Console and submit `/sitemap.xml`.

## The blog

- `content/keywords.json` is the queue: 30+ long-tail keywords, each mapped to a product. The action
  takes the first `used: false`, writes a 900–1400 word post with `claude-opus-5`, links the product,
  saves `content/blog/<slug>.md`, marks the keyword used and pushes. When every keyword is used it
  recycles the oldest with a new angle. Add keywords any time.
- Schedule: Monday and Thursday 13:00 UTC. Run it by hand from GitHub → Actions → "Write blog post"
  → Run workflow (optionally with a keyword).
- Cost: roughly $0.10–0.20 per post.
- If a post is bad, delete the `.md` file and push. To write one yourself, add a `.md` with the same
  frontmatter (`title`, `description`, `date`, `product`, `keyword`, `tags`).
- A failed run emails you through GitHub's normal workflow-failure notifications.

## Emails

All templates are in `src/lib/`: `delivery.ts` (purchase, resend), `sequence.ts` (lead magnet + 5
welcome emails and their day offsets), `report.ts` (Monday report), `alerts.ts` (failures). They are
plain HTML strings, no builder, so edits are just text changes. Every marketing email carries an
unsubscribe link and a `List-Unsubscribe` header.

## Marketplaces (Etsy, Gumroad)

Each product folder has `listing-etsy.md`, `listing-gumroad.md`, `listing-etsy.png` (2700×2025) and
`listing-gumroad.png` (1280×720). Copy the text into the marketplace, upload the files from `files/`,
use the images. Keep prices the same as the site so nobody feels cheated.

## When something breaks

You get an alert email with the source name. Then:

| Source | Likely cause | Fix |
|---|---|---|
| `stripe-webhook` | Resend down, DB down, or product slug missing | Stripe retries for 3 days. Check Vercel → Logs. Once fixed, Stripe → Webhooks → resend the event. |
| `checkout` | bad Stripe key, Stripe Tax not enabled | Stripe → Developers; make sure Tax is on and the key matches the mode. |
| `cron-sequence` | Resend key or domain problem | Resend dashboard → Logs. |
| `cron-weekly-report` | DB unreachable | Vercel → Storage; check `DATABASE_URL`. |
| `subscribe` / `resend-link` | DB or Resend | same as above |
| blog action failed | expired `ANTHROPIC_API_KEY`, rate limit, or bad JSON | GitHub → Actions → the run's log. Re-run it. |

Records: `orders`, `subscribers`, `events` (errors), `email_log`, `pageviews` tables. Browse them in
Neon's dashboard or with `psql $DATABASE_URL`.

Refund a purchase: refund in Stripe; the `charge.refunded` webhook marks the order refunded and the
buyer's resend page stops offering it.

## Project layout

```
products/           one folder per product (deliverables, copy, previews, listings)
content/blog/       Markdown posts;  content/keywords.json = blog queue
src/app/            pages and API routes (App Router)
src/lib/            products, blog, db, stripe, email, delivery, sequence, report, alerts, tokens
scripts/            write-post.ts (blog), previews.ts, listings.ts, render_page.py
.github/workflows/  blog.yml (twice weekly), products.yml (previews on product changes)
vercel.json         cron schedules
```
