import type { Metadata } from "next";
import Link from "next/link";
import { site } from "@/lib/site";

export const metadata: Metadata = { title: "About", description: `${site.name} is run by a working pool-service operator. Here's why the tools exist and how they're made.`, alternates: { canonical: "/about" } };

export default function About() {
  return (
    <div className="container-x py-10 sm:py-14">
      <div className="max-w-2xl prose">
        <h1 className="text-3xl sm:text-4xl font-bold text-navy !mt-0">About {site.name}</h1>
        <p>I run a pool service route. Not a software company, not a marketing agency: a truck, a route, chemicals in the back, and customers who want their pool blue on Friday.</p>
        <p>Every tool on this site started as a spreadsheet or a Word file I made because I needed it that week. A pricing calculator because I was underpricing and couldn&apos;t see it. A route board because I was driving across town twice a day. A service agreement because a customer blamed me for a green pool I couldn&apos;t reach for two weeks. A hiring kit because my first tech hire went badly and the second one needed to go better.</p>
        <p>I cleaned them up so someone else could open them and start typing without a walkthrough. Where a tool applies to lawn care, house cleaning, pressure washing or pest control as much as it does to pools, I built versions for those trades too, with numbers and clauses that fit how those jobs actually go.</p>
        <h2>What you can expect</h2>
        <ul>
          <li><b>Working files.</b> Calculators have real formulas and example numbers already in them. Templates are editable Word files with a PDF copy. Logs are set up to print.</li>
          <li><b>Excel and Google Sheets.</b> Every spreadsheet uses standard functions, so it works in both.</li>
          <li><b>No subscriptions, no accounts.</b> You pay once, the files arrive by email, and you can get a fresh download link any time from the <Link href="/resend-my-link">resend page</Link>.</li>
          <li><b>A straight refund policy.</b> If a tool doesn&apos;t do what the product page says, reply to your receipt and you get your money back. Details on the <Link href="/refunds">refund page</Link>.</li>
        </ul>
        <h2>Questions or ideas</h2>
        <p>{site.supportEmail ? <>Email <a href={`mailto:${site.supportEmail}`}>{site.supportEmail}</a>. </> : null}If there&apos;s a tool you wish existed for your trade, tell me. The best products here came from someone asking.</p>
      </div>
    </div>
  );
}
