import type { Metadata } from "next";
import { site } from "@/lib/site";
import { legal } from "@/lib/legal";
export const metadata: Metadata = { title: "Privacy policy", alternates: { canonical: "/privacy" } };
export default function Privacy() {
  return (
    <div className="container-x py-10 sm:py-14"><div className="max-w-2xl prose">
      <h1 className="text-3xl font-bold text-navy !mt-0">Privacy policy</h1>
      <p className="text-sm text-muted">Last updated {legal.updated}</p>
      <p>{site.name} is operated by {legal.entity}. This page explains what we collect, why, and who else touches it. The short version: we collect as little as we can, we don&apos;t sell it, and we don&apos;t use tracking cookies.</p>
      <h2>What we collect</h2>
      <ul>
        <li><b>When you buy something:</b> your email address, the product, the amount, the date, your country (for sales tax) and the Stripe transaction ID. Your card details go directly to Stripe; we never see them.</li>
        <li><b>When you sign up for the free download:</b> your email address, the page you signed up from, and which emails in the welcome series have been sent to you.</li>
        <li><b>When you visit:</b> an anonymous page-view count per page per day (no IP addresses, no cookies, no user IDs). Our host, Vercel, may also collect standard server logs and aggregate analytics.</li>
        <li><b>When you email us:</b> whatever you send, so we can reply.</li>
      </ul>
      <h2>How we use it</h2>
      <ul>
        <li>To deliver your files and re-send download links when you ask.</li>
        <li>To send you the free download and a short welcome series (up to five emails). Every one has an unsubscribe link, and one click stops them.</li>
        <li>To handle refunds, answer questions and comply with tax law.</li>
        <li>To see which pages and posts people read, in aggregate, so we can write better ones.</li>
      </ul>
      <h2>Who else processes it</h2>
      <ul>
        <li><b>Stripe</b> (payments and sales tax)</li>
        <li><b>Resend</b> (sending email)</li>
        <li><b>Vercel</b> (hosting and database)</li>
        <li><b>GitHub</b> (where the site&apos;s code lives; no customer data)</li>
      </ul>
      <p>Each of these has its own privacy policy. We don&apos;t sell or rent your information to anyone, and we don&apos;t share it with advertisers.</p>
      <h2>Cookies</h2>
      <p>We don&apos;t set tracking or advertising cookies. Stripe&apos;s checkout page sets its own cookies for fraud prevention while you&apos;re on it.</p>
      <h2>How long we keep it</h2>
      <p>Purchase records are kept as long as required for tax and accounting purposes (typically seven years). Email-list records are kept until you unsubscribe or ask us to delete them. Page-view counts are aggregate and kept indefinitely.</p>
      <h2>Your choices</h2>
      <p>You can unsubscribe from any email with the link at the bottom. You can ask us to see, correct or delete the data we hold about you by emailing {site.supportEmail ? <a href={`mailto:${site.supportEmail}`}>{site.supportEmail}</a> : "us"}; we&apos;ll do it within 30 days, except where we must keep a purchase record for tax law.</p>
      <h2>Children</h2>
      <p>This site is for business owners and isn&apos;t directed at children under 16. We don&apos;t knowingly collect their data.</p>
      <h2>Changes</h2>
      <p>If this policy changes in a way that matters, we&apos;ll update the date at the top. Continued use of the site after that means you accept the new version.</p>
    </div></div>
  );
}
