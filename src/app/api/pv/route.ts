import { NextResponse } from "next/server";
import { q } from "@/lib/db";

export const runtime = "nodejs";

/** Tiny first-party page-view counter used for the weekly report. No cookies, no IPs. */
export async function POST(req: Request) {
  try {
    const { path } = (await req.json()) as { path?: string };
    if (typeof path !== "string" || !path.startsWith("/") || path.length > 200) return NextResponse.json({ ok: false });
    const clean = path.split("?")[0];
    await q(
      `INSERT INTO pageviews (day, path, count) VALUES (CURRENT_DATE, $1, 1)
       ON CONFLICT (day, path) DO UPDATE SET count = pageviews.count + 1`,
      [clean],
    );
  } catch {
    /* never fail the page for analytics */
  }
  return NextResponse.json({ ok: true });
}
