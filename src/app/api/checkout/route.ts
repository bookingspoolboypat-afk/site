import { NextResponse } from "next/server";
import { z } from "zod";
import { stripe, stripeConfigured } from "@/lib/stripe";
import { getProduct } from "@/lib/products";
import { site, absUrl } from "@/lib/site";
import { alert } from "@/lib/alerts";

export const runtime = "nodejs";

const Body = z.object({ slug: z.string().regex(/^[a-z0-9-]+$/), email: z.string().email().optional() });

export async function POST(req: Request) {
  let slug = "";
  try {
    const parsed = Body.safeParse(await req.json().catch(() => ({})));
    if (!parsed.success) return NextResponse.json({ error: "Bad request" }, { status: 400 });
    slug = parsed.data.slug;
    const product = getProduct(slug);
    if (!product || !product.active || product.free) return NextResponse.json({ error: "Product not found" }, { status: 404 });
    if (!stripeConfigured()) return NextResponse.json({ error: "Checkout is not configured yet." }, { status: 503 });

    const session = await stripe().checkout.sessions.create({
      mode: "payment",
      line_items: [
        {
          quantity: 1,
          price_data: {
            currency: "usd",
            unit_amount: product.price * 100,
            tax_behavior: "exclusive",
            product_data: {
              name: product.name,
              description: product.tagline,
              tax_code: product.taxCode,
              images: product.hasPreview ? [absUrl(`/products/${product.slug}/preview.png`)] : undefined,
              metadata: { product_slug: product.slug },
            },
          },
        },
      ],
      automatic_tax: { enabled: true },
      billing_address_collection: "auto",
      allow_promotion_codes: true,
      customer_email: parsed.data.email,
      customer_creation: "if_required",
      invoice_creation: { enabled: false },
      metadata: { product_slug: product.slug },
      payment_intent_data: { description: `${site.name}: ${product.name}` },
      success_url: absUrl(`/thank-you?session_id={CHECKOUT_SESSION_ID}`),
      cancel_url: absUrl(`/products/${product.slug}?cancelled=1`),
      consent_collection: { terms_of_service: "required" },
      custom_text: {
        terms_of_service_acceptance: { message: `I agree to the [terms](${absUrl("/terms")}) and [refund policy](${absUrl("/refunds")}). Digital files are delivered by email after payment.` },
        submit: { message: `Your download link is emailed the moment payment clears.` },
      },
    });
    return NextResponse.json({ url: session.url });
  } catch (e) {
    await alert("checkout", e, { slug });
    return NextResponse.json({ error: "Could not start checkout. Please try again in a minute." }, { status: 500 });
  }
}
