import type { Metadata } from "next";
import Link from "next/link";
import { site } from "@/lib/site";
import { legal } from "@/lib/legal";
export const metadata: Metadata = { title: "Terms of service", alternates: { canonical: "/terms" } };
export default function Terms() {
  return (
    <div className="container-x py-10 sm:py-14"><div className="max-w-2xl prose">
      <h1 className="text-3xl font-bold text-navy !mt-0">Terms of service</h1>
      <p className="text-sm text-muted">Last updated {legal.updated}</p>
      <p>These terms cover your purchase and use of digital products from {site.name} (&quot;we&quot;, &quot;us&quot;), operated by {legal.entity}. By buying or downloading anything from this site you agree to them.</p>
      <h2>1. What you&apos;re buying</h2>
      <p>Every product is a digital file or set of files (spreadsheets, documents, PDFs, importable packs). Nothing is shipped. After payment we email you a download link that works for {site.downloadDays} days; you can request a fresh link any time at <Link href="/resend-my-link">/resend-my-link</Link>. Prices are in US dollars and exclude sales tax, which is calculated at checkout based on your address.</p>
      <h2>2. License</h2>
      <p>When you buy a product you get a non-exclusive, non-transferable license to use and modify it inside your own business, on as many of your own devices and with as many of your own staff as you like. You may not resell, share, sublicense, publish or give away the files or modified versions of them, or use them to build a competing product. Sending a completed estimate, invoice or agreement to your own customer is of course fine; that&apos;s what they&apos;re for.</p>
      <h2>3. Not professional advice</h2>
      <p>Templates, calculators and guides are general tools built from operating experience. They are not legal, tax, accounting or safety advice, and they don&apos;t account for the laws of your state or country. Contracts and forms should be reviewed by a local attorney before you rely on them. Chemical dosing tools give estimates; always follow product labels and test your water. You are responsible for how you use the tools and for the prices, terms and decisions you make with them.</p>
      <h2>4. Refunds</h2>
      <p>See the <Link href="/refunds">refund policy</Link>. In short: if a product doesn&apos;t do what its page says, tell us within 14 days and you get your money back.</p>
      <h2>5. Your account and data</h2>
      <p>There are no accounts. We keep a record of your purchase (email, product, amount, date) so we can re-send links and handle refunds. See the <Link href="/privacy">privacy policy</Link>.</p>
      <h2>6. Availability and changes</h2>
      <p>We may update, improve or retire products and change prices at any time. A purchase gives you the version available at the time of download; we may, but don&apos;t have to, provide updates.</p>
      <h2>7. Limitation of liability</h2>
      <p>To the fullest extent allowed by law, our total liability for any claim related to a product is limited to the amount you paid for it. We are not liable for indirect or consequential losses, including lost profits, lost customers or disputes with your own clients, arising from use of the products.</p>
      <h2>8. Governing law</h2>
      <p>These terms are governed by the laws of {legal.state}, United States, without regard to conflict-of-law rules. If any part is found unenforceable, the rest still applies.</p>
      <h2>9. Contact</h2>
      <p>Questions about these terms: {site.supportEmail ? <a href={`mailto:${site.supportEmail}`}>{site.supportEmail}</a> : "reply to any email from us."}</p>
    </div></div>
  );
}
