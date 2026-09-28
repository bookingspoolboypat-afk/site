import { NextResponse } from "next/server";
import { cronAuthorized } from "@/lib/cron";
import { sendWeeklyReport } from "@/lib/report";
import { alert } from "@/lib/alerts";
import { logEvent } from "@/lib/db";

export const runtime = "nodejs";
export const maxDuration = 60;

export async function GET(req: Request) {
  if (!cronAuthorized(req)) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  try {
    const r = await sendWeeklyReport();
    await logEvent("info", "cron-weekly-report", `sent: ${r.sales.n} sales`);
    return NextResponse.json({ ok: true, sales: r.sales, views: r.views });
  } catch (e) {
    await alert("cron-weekly-report", e);
    return NextResponse.json({ error: "failed" }, { status: 500 });
  }
}
