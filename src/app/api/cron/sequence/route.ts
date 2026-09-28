import { NextResponse } from "next/server";
import { cronAuthorized } from "@/lib/cron";
import { runSequence } from "@/lib/sequence";
import { alert } from "@/lib/alerts";
import { logEvent } from "@/lib/db";

export const runtime = "nodejs";
export const maxDuration = 60;

export async function GET(req: Request) {
  if (!cronAuthorized(req)) return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  try {
    const result = await runSequence();
    await logEvent("info", "cron-sequence", `sent ${result.sent}/${result.due}`, result.errors.length ? result.errors : undefined);
    if (result.errors.length) await alert("cron-sequence", new Error(`${result.errors.length} welcome emails failed`), { errors: result.errors.slice(0, 10) });
    return NextResponse.json(result);
  } catch (e) {
    await alert("cron-sequence", e);
    return NextResponse.json({ error: "failed" }, { status: 500 });
  }
}
