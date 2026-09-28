import type { Metadata } from "next";
import Link from "next/link";
import { stripe, stripeConfigured } from "@/lib/stripe";
import { getProduct } from "@/lib/products";
import { downloadLink } from "@/lib/download";
import { site } from "@/lib/site";

export const metadata: Metadata = { title: "Thank you", robots: { index: false } };
export const dynamic = "force-dynamic";

export default async function ThankYou({ searchParams }: { searchParams: Promise<{ session_id?: string }> }) {
  const { session_id } = await searchParams;
  let email = "", productName = "", link = "";
  if (session_id && stripeConfigured()) {
    try {
      const s = await stripe().checkout.sessions.retrieve(session_id);
      const product = getProduct(s.metadata?.product_slug ?? "");
      if (s.payment_status === "paid" && product) {
        email = s.customer_details?.email ?? "";
        productName = product.name;
        link = downloadLink(email, product.slug, s.id);
      }
    } catch {
      /* fall through to the generic message */
    }
  }
  return (
    <div className="container-x py-14 sm:py-20 max-w-2xl">
      <p className="badge mb-4">Payment received</p>
      <h1 className="text-3xl sm:text-4xl font-bold text-navy">{productName ? `Thanks for buying ${productName}` : "Thank you"}</h1>
      <p className="mt-4 text-lg text-gray-700">
        {email ? <>Your download link is on its way to <b>{email}</b>. It usually arrives within a minute; check spam or promotions if it doesn&apos;t.</> : <>Your download link is on its way to the email you used at checkout.</>}
      </p>
      {link && (
        <div className="mt-6">
          <a href={link} className="btn btn-primary text-base">Download now</a>
          <p className="mt-2 text-xs text-muted">Same link as the email. Valid for {site.downloadDays} days.</p>
        </div>
      )}
      <p className="mt-8 text-sm text-muted">Need it again later? <Link href="/resend-my-link" className="text-teal underline">Resend my link</Link>. Something not working? Reply to the receipt email.</p>
    </div>
  );
}
