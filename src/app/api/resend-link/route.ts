import { NextResponse } from "next/server";
import { z } from "zod";
import { q, one } from "@/lib/db";
import { sendResendLinksEmail, type OrderRow } from "@/lib/delivery";
import { alert } from "@/lib/alerts";

export const runtime = "nodejs";

export async function POST(req: Request) {
  const parsed = z.object({ email: z.string().email() }).safeParse(await req.json().catch(() => ({})));
  if (!parsed.success) return NextResponse.json({ error: "Enter a valid email address." }, { status: 400 });
  const email = parsed.data.email.trim().toLowerCase();
  try {
    // Same response whether or not we know the email, so the form can't be used to probe customers.
    const recent = await one("SELECT COUNT(*)::int AS n FROM email_log WHERE to_email = $1 AND kind = 'resend' AND created_at > NOW() - INTERVAL '1 day'", [email]);
    if ((recent?.n as number) >= 3) return NextResponse.json({ ok: true });
    const orders = await q<OrderRow>(
      "SELECT * FROM orders WHERE LOWER(email) = $1 AND status = 'paid' ORDER BY created_at DESC",
      [email],
    );
    if (orders.length) await sendResendLinksEmail(email, orders);
    return NextResponse.json({ ok: true });
  } catch (e) {
    await alert("resend-link", e, { email });
    return NextResponse.json({ error: "Something went wrong. Try again in a minute." }, { status: 500 });
  }
}
