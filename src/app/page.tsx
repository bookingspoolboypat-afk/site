import Link from "next/link";
import { getAllProducts } from "@/lib/products";
import { getAllPosts } from "@/lib/blog";
import { site, absUrl } from "@/lib/site";
import { ProductCard } from "@/components/ProductCard";
import { SignupForm } from "@/components/SignupForm";
import { JsonLd } from "@/components/JsonLd";

export default function Home() {
  const products = getAllProducts();
  const posts = getAllPosts().slice(0, 3);
  const categories = Array.from(new Set(products.map((p) => p.category)));
  return (
    <>
      <JsonLd
        data={[
          { "@context": "https://schema.org", "@type": "Organization", name: site.name, url: site.url, logo: absUrl("/icon.png") },
          { "@context": "https://schema.org", "@type": "WebSite", name: site.name, url: site.url },
        ]}
      />
      <section className="bg-gradient-to-b from-sand to-white">
        <div className="container-x py-14 sm:py-20 grid gap-10 lg:grid-cols-2 lg:items-center">
          <div>
            <p className="badge mb-4">Built on a real pool route</p>
            <h1 className="text-4xl sm:text-5xl font-bold tracking-tight text-navy leading-[1.1]">Price it right. Bill it fast. Stop giving work away.</h1>
            <p className="mt-5 text-lg text-gray-700 leading-relaxed max-w-xl">
              Pricing calculators, estimate and invoice templates, route planners, service agreements and hiring kits for pool, lawn, cleaning, pressure-washing and pest-control businesses. Spreadsheets and documents that work the day you download them. One payment, no subscription.
            </p>
            <div className="mt-7 flex flex-col sm:flex-row gap-3">
              <Link href="#tools" className="btn btn-primary text-base">Browse the tools</Link>
              <Link href="/free" className="btn btn-secondary text-base">Get the free pricing cheat sheet</Link>
            </div>
            <ul className="mt-8 grid grid-cols-2 gap-3 text-sm text-gray-700 max-w-md">
              <li className="flex gap-2"><Check /> Works in Excel and Google Sheets</li>
              <li className="flex gap-2"><Check /> Instant download by email</li>
              <li className="flex gap-2"><Check /> Editable Word and PDF files</li>
              <li className="flex gap-2"><Check /> Refund if it doesn&apos;t earn its keep</li>
            </ul>
          </div>
          <div className="hidden lg:block">
            <HeroArt />
          </div>
        </div>
      </section>

      <section id="tools" className="container-x py-12 sm:py-16 scroll-mt-16">
        <div className="flex items-end justify-between gap-4 mb-6">
          <div>
            <h2 className="text-2xl sm:text-3xl font-bold text-navy">The tools</h2>
            <p className="text-muted mt-1">{products.length} products, $9 to $29 each. Every one was built for a job that actually comes up on a route.</p>
          </div>
        </div>
        <div className="flex flex-wrap gap-2 mb-6 text-sm">
          {categories.map((c) => (
            <a key={c} href={`#cat-${c}`} className="badge hover:bg-navy hover:text-white">{site.categoryLabels[c] ?? c}</a>
          ))}
        </div>
        {categories.map((c) => (
          <div key={c} id={`cat-${c}`} className="mb-10 scroll-mt-20">
            <h3 className="text-lg font-semibold text-navy mb-3">{site.categoryLabels[c] ?? c}</h3>
            <div className="grid gap-5 sm:grid-cols-2 lg:grid-cols-3">
              {products.filter((p) => p.category === c).map((p, i) => <ProductCard key={p.slug} p={p} priority={i < 3} />)}
            </div>
          </div>
        ))}
      </section>

      <section className="bg-navy text-white">
        <div className="container-x py-12 sm:py-16 grid gap-8 lg:grid-cols-2 lg:items-center">
          <div>
            <h2 className="text-2xl sm:text-3xl font-bold">Free: the home-service pricing cheat sheet</h2>
            <p className="mt-3 text-white/80 leading-relaxed">The pricing formula with worked examples, 2026 ballpark rates for pool, lawn, cleaning, pressure washing and pest control, and the seven mistakes that keep new operators underpaid. Three pages, no fluff.</p>
          </div>
          <div className="rounded-2xl bg-white/10 p-5">
            <SignupForm source="home" compact />
            <p className="mt-3 text-xs text-white/60">Plus five short emails on pricing, estimates, agreements and routing. Unsubscribe any time.</p>
          </div>
        </div>
      </section>

      <section className="container-x py-12 sm:py-16">
        <div className="grid gap-8 md:grid-cols-3">
          <Why title="Made by an operator" body="I run a pool route. Every tool here started as something I needed on a Tuesday, then got cleaned up so someone else could use it without a walkthrough." />
          <Why title="Working files, not PDFs of ideas" body="Calculators have real formulas and example numbers. Agreements are editable Word files. Logs are set up to print. You open it and start typing." />
          <Why title="Cheap and yours" body="One payment per tool, between $9 and $29. No subscription, no account, no software to learn. Download links can be re-sent any time." />
        </div>
      </section>

      {posts.length > 0 && (
        <section className="container-x pb-12 sm:pb-16">
          <div className="flex items-end justify-between mb-5">
            <h2 className="text-2xl font-bold text-navy">From the blog</h2>
            <Link href="/blog" className="text-teal font-medium text-sm">All posts →</Link>
          </div>
          <div className="grid gap-5 md:grid-cols-3">
            {posts.map((post) => (
              <Link key={post.slug} href={`/blog/${post.slug}`} className="rounded-2xl border border-line p-5 hover:border-navy/40 transition">
                <div className="text-xs text-muted">{new Date(post.date).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" })} · {post.readingMinutes} min</div>
                <h3 className="mt-2 font-semibold text-navy leading-snug">{post.title}</h3>
                <p className="mt-2 text-sm text-muted line-clamp-3">{post.description}</p>
              </Link>
            ))}
          </div>
        </section>
      )}
    </>
  );
}

function Why({ title, body }: { title: string; body: string }) {
  return (
    <div>
      <h3 className="font-semibold text-navy text-lg">{title}</h3>
      <p className="mt-2 text-gray-700 leading-relaxed">{body}</p>
    </div>
  );
}
function Check() {
  return <svg className="mt-0.5 h-4 w-4 shrink-0 text-teal" viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path fillRule="evenodd" d="M16.7 5.3a1 1 0 010 1.4l-8 8a1 1 0 01-1.4 0l-4-4a1 1 0 111.4-1.4L8 12.6l7.3-7.3a1 1 0 011.4 0z" clipRule="evenodd" /></svg>;
}
function HeroArt() {
  return (
    <div className="relative rounded-3xl bg-white border border-line shadow-lg p-6 rotate-1">
      <div className="text-xs font-semibold text-muted uppercase tracking-wide">Pool Service Pricing Calculator</div>
      <table className="mt-3 w-full text-sm">
        <thead><tr className="text-left text-white bg-navy"><th className="p-2 rounded-l">Pool size</th><th className="p-2">Cost / visit</th><th className="p-2">Price / visit</th><th className="p-2 rounded-r">Monthly</th></tr></thead>
        <tbody className="[&_td]:p-2 [&_tr]:border-b [&_tr]:border-line">
          <tr><td>10,000 gal</td><td>$18.40</td><td className="font-semibold">$31</td><td className="font-semibold text-teal">$135</td></tr>
          <tr><td>15,000 gal</td><td>$21.10</td><td className="font-semibold">$36</td><td className="font-semibold text-teal">$155</td></tr>
          <tr><td>20,000 gal</td><td>$24.60</td><td className="font-semibold">$42</td><td className="font-semibold text-teal">$180</td></tr>
          <tr><td>30,000 gal</td><td>$30.90</td><td className="font-semibold">$52</td><td className="font-semibold text-teal">$225</td></tr>
        </tbody>
      </table>
      <div className="mt-4 grid grid-cols-3 gap-3 text-center">
        <Stat label="Target margin" v="40%" /><Stat label="Drive / stop" v="7 min" /><Stat label="Profit / day" v="$412" />
      </div>
    </div>
  );
}
function Stat({ label, v }: { label: string; v: string }) {
  return <div className="rounded-xl bg-sand p-3"><div className="text-lg font-bold text-navy">{v}</div><div className="text-xs text-muted">{label}</div></div>;
}
