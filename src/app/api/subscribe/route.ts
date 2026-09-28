import { NextResponse } from "next/server";
import { z } from "zod";
import { subscribe } from "@/lib/sequence";
import { alert } from "@/lib/alerts";

export const runtime = "nodejs";

const Body = z.object({ email: z.string().email(), source: z.string().max(60).optional(), website: z.string().optional() });

export async function POST(req: Request) {
  const parsed = Body.safeParse(await req.json().catch(() => ({})));
  if (!parsed.success) return NextResponse.json({ error: "Enter a valid email address." }, { status: 400 });
  if (parsed.data.website) return NextResponse.json({ ok: true }); // honeypot filled by a bot
  try {
    await subscribe(parsed.data.email, parsed.data.source ?? "site");
    return NextResponse.json({ ok: true });
  } catch (e) {
    await alert("subscribe", e, { email: parsed.data.email });
    return NextResponse.json({ error: "Could not sign you up right now. Try again in a minute." }, { status: 500 });
  }
}
