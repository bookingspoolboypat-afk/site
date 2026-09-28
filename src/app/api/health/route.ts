import { NextResponse } from "next/server";
import { one } from "@/lib/db";
import { getAllProducts } from "@/lib/products";

export const runtime = "nodejs";

export async function GET() {
  const checks = {
    db: false,
    products: getAllProducts().length,
    stripe: Boolean(process.env.STRIPE_SECRET_KEY),
    stripeWebhook: Boolean(process.env.STRIPE_WEBHOOK_SECRET),
    resend: Boolean(process.env.RESEND_API_KEY),
    downloadSecret: Boolean(process.env.DOWNLOAD_SECRET),
    cronSecret: Boolean(process.env.CRON_SECRET),
    ownerEmail: Boolean(process.env.OWNER_EMAIL),
    database: process.env.DATABASE_URL ? "postgres" : "pglite (local only)",
  };
  try {
    checks.db = Boolean(await one("SELECT 1 AS ok"));
  } catch {}
  const ok = checks.db && checks.products > 0;
  return NextResponse.json({ ok, checks }, { status: ok ? 200 : 503 });
}
