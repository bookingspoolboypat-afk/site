import type { Metadata } from "next";
import Link from "next/link";
import { site } from "@/lib/site";
import { legal } from "@/lib/legal";
export const metadata: Metadata = { title: "Refund policy", alternates: { canonical: "/refunds" } };
export default function Refunds() {
  return (
    <div className="container-x py-10 sm:py-14"><div className="max-w-2xl prose">
      <h1 className="text-3xl font-bold text-navy !mt-0">Refund policy</h1>
      <p className="text-sm text-muted">Last updated {legal.updated}</p>
      <p>Digital files can&apos;t be returned, so here is the deal instead.</p>
      <h2>14-day guarantee</h2>
      <p>If a product doesn&apos;t do what its product page says it does, or a file won&apos;t open in Excel, Google Sheets, Word or a normal PDF reader, tell us within 14 days of purchase and we&apos;ll refund the full amount. Reply to your receipt email{site.supportEmail ? <> or write to <a href={`mailto:${site.supportEmail}`}>{site.supportEmail}</a></> : null} and say which product and what went wrong. We&apos;ll usually try to fix the problem first (most issues are a two-minute answer), and refund if that doesn&apos;t sort it.</p>
      <h2>What isn&apos;t refunded</h2>
      <ul>
        <li>Changing your mind after downloading, when the product works as described.</li>
        <li>Buying the same product twice by accident more than 14 days ago (within 14 days, we&apos;ll refund the duplicate; just ask).</li>
        <li>The free download, which was free.</li>
      </ul>
      <h2>How refunds work</h2>
      <p>Refunds go back to the original payment method through Stripe, usually within 5 to 10 business days depending on your bank. Sales tax is refunded with the purchase. Once refunded, your license to use the product ends and you should delete the files.</p>
      <h2>Lost download links</h2>
      <p>An expired link isn&apos;t a refund reason; it&apos;s a one-click fix at <Link href="/resend-my-link">/resend-my-link</Link>.</p>
      <p className="text-sm text-muted">Nothing here limits any rights you have under the consumer laws of your state or country. This policy is part of our <Link href="/terms">terms</Link>.</p>
    </div></div>
  );
}
