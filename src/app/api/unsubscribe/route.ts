import { NextResponse } from "next/server";
import { unsubscribe } from "@/lib/sequence";

export const runtime = "nodejs";

async function handle(req: Request) {
  const t = new URL(req.url).searchParams.get("t") ?? "";
  const ok = t ? await unsubscribe(t) : false;
  const body = `<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>Unsubscribed</title>
<body style="font-family:system-ui;max-width:32rem;margin:4rem auto;padding:0 1rem;line-height:1.5">
<h1>${ok ? "You're unsubscribed" : "Link not recognized"}</h1><p>${ok ? "No more emails from the welcome series. Purchase receipts and download links still arrive when you buy something." : "This unsubscribe link is invalid or was already used."}</p></body>`;
  return new NextResponse(body, { headers: { "content-type": "text/html; charset=utf-8" } });
}
export const GET = handle;
export const POST = handle; // RFC 8058 one-click
