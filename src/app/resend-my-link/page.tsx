import type { Metadata } from "next";
import { ResendForm } from "@/components/ResendForm";
import { site } from "@/lib/site";

export const metadata: Metadata = { title: "Resend my download link", description: "Lost your download link? Enter the email you bought with and fresh links for every purchase are sent immediately.", alternates: { canonical: "/resend-my-link" } };

export default function ResendPage() {
  return (
    <div className="container-x py-12 sm:py-16 max-w-2xl">
      <h1 className="text-3xl font-bold text-navy">Resend my download links</h1>
      <p className="mt-3 text-gray-700">Download links expire after {site.downloadDays} days. Enter the email address you used at checkout and fresh links for everything you&apos;ve bought are sent right away. No account needed.</p>
      <div className="mt-6"><ResendForm /></div>
      <p className="mt-6 text-sm text-muted">Bought under a different email, or the email never arrives? {site.supportEmail ? <>Write to <a className="text-teal underline" href={`mailto:${site.supportEmail}`}>{site.supportEmail}</a> with the name on the card and the date.</> : "Reply to your purchase receipt and it'll get sorted."}</p>
    </div>
  );
}
