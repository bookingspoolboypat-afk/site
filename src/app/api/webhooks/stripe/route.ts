import { NextResponse } from "next/server";
import type Stripe from "stripe";
import { stripe } from "@/lib/stripe";
import { fulfillCheckoutSession } from "@/lib/delivery";
import { alert } from "@/lib/alerts";
import { logEvent } from "@/lib/db";

export const runtime = "nodejs";

export async function POST(req: Request) {
  const sig = req.headers.get("stripe-signature");
  const secret = process.env.STRIPE_WEBHOOK_SECRET;
  if (!sig || !secret) return NextResponse.json({ error: "Webhook not configured" }, { status: 500 });

  let event: Stripe.Event;
  const body = await req.text();
  try {
    event = stripe().webhooks.constructEvent(body, sig, secret);
  } catch (e) {
    await logEvent("warn", "stripe-webhook", "Bad signature", { message: (e as Error).message });
    return NextResponse.json({ error: "Bad signature" }, { status: 400 });
  }

  try {
    switch (event.type) {
      case "checkout.session.completed":
      case "checkout.session.async_payment_succeeded": {
        const s = event.data.object;
        const session = s.customer_details ? s : await stripe().checkout.sessions.retrieve(s.id);
        const result = await fulfillCheckoutSession(session);
        await logEvent("info", "stripe-webhook", `${event.type} ${session.id}`, result);
        break;
      }
      case "checkout.session.async_payment_failed":
        await logEvent("warn", "stripe-webhook", `Async payment failed ${event.data.object.id}`);
        break;
      case "charge.refunded": {
        const pi = event.data.object.payment_intent;
        const id = typeof pi === "string" ? pi : pi?.id;
        if (id) {
          const { q } = await import("@/lib/db");
          await q("UPDATE orders SET status = 'refunded' WHERE payment_intent = $1", [id]);
        }
        break;
      }
      default:
        break;
    }
    return NextResponse.json({ received: true });
  } catch (e) {
    // Stripe retries on non-2xx, which is what we want for a transient delivery failure.
    await alert("stripe-webhook", e, { eventId: event.id, type: event.type });
    return NextResponse.json({ error: "Handler failed" }, { status: 500 });
  }
}
