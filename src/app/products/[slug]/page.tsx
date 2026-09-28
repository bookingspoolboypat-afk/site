import type { Metadata } from "next";
import Link from "next/link";
import Image from "next/image";
import { notFound } from "next/navigation";
import { getAllProducts, getProduct, formatPrice } from "@/lib/products";
import { getPostsForProduct } from "@/lib/blog";
import { site, absUrl } from "@/lib/site";
import { BuyButton } from "@/components/BuyButton";
import { Faq } from "@/components/Faq";
import { JsonLd } from "@/components/JsonLd";
import { ProductCard } from "@/components/ProductCard";
import { SignupForm } from "@/components/SignupForm";

type Props = { params: Promise<{ slug: string }> };

export function generateStaticParams() {
  return getAllProducts({ includeFree: true }).map((p) => ({ slug: p.slug }));
}

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const { slug } = await params;
  const p = getProduct(slug);
  if (!p) return {};
  return {
    title: p.name,
    description: p.tagline,
    alternates: { canonical: `/products/${p.slug}` },
    openGraph: { title: p.name, description: p.tagline, url: absUrl(`/products/${p.slug}`), type: "website" },
  };
}

export default async function ProductPage({ params }: Props) {
  const { slug } = await params;
  const p = getProduct(slug);
  if (!p || !p.active) notFound();
  const posts = getPostsForProduct(p.slug);
  const related = getAllProducts().filter((x) => x.slug !== p.slug && (x.category === p.category || x.industries.some((i) => p.industries.includes(i)))).slice(0, 3);
  const jsonLd: Record<string, unknown>[] = [
    {
      "@context": "https://schema.org",
      "@type": "Product",
      name: p.name,
      description: p.tagline,
      image: absUrl(`/products/${p.slug}/preview.png`),
      brand: { "@type": "Brand", name: site.name },
      category: site.categoryLabels[p.category] ?? p.category,
      offers: { "@type": "Offer", price: p.price, priceCurrency: "USD", availability: "https://schema.org/InStock", url: absUrl(`/products/${p.slug}`) },
    },
    { "@context": "https://schema.org", "@type": "BreadcrumbList", itemListElement: [
      { "@type": "ListItem", position: 1, name: "Tools", item: absUrl("/#tools") },
      { "@type": "ListItem", position: 2, name: p.name, item: absUrl(`/products/${p.slug}`) } ] },
  ];
  if (p.faq.length)
    jsonLd.push({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: p.faq.map((f) => ({ "@type": "Question", name: f.q, acceptedAnswer: { "@type": "Answer", text: f.a } })) });

  return (
    <article className="container-x py-8 sm:py-12">
      <JsonLd data={jsonLd} />
      <nav className="text-sm text-muted mb-4"><Link href="/#tools" className="hover:text-teal">Tools</Link> <span className="mx-1">/</span> {site.categoryLabels[p.category] ?? p.category}</nav>
      <div className="grid gap-8 lg:grid-cols-5">
        <div className="lg:col-span-3">
          <div className="relative aspect-[3/2] rounded-2xl overflow-hidden border border-line bg-sand">
            <Image src={`/products/${p.slug}/preview.png`} alt={`${p.name} preview`} fill sizes="(max-width: 1024px) 100vw, 60vw" className="object-cover" priority unoptimized />
          </div>
        </div>
        <div className="lg:col-span-2">
          <div className="flex flex-wrap gap-1.5 mb-3">
            {p.industries.map((i) => <span key={i} className="badge">{site.industryLabels[i] ?? i}</span>)}
          </div>
          <h1 className="text-3xl font-bold text-navy leading-tight">{p.name}</h1>
          <p className="mt-3 text-lg text-gray-700">{p.tagline}</p>
          <div className="mt-5 text-3xl font-bold">{formatPrice(p.price)} <span className="text-base font-normal text-muted">one-time</span></div>
          {p.free ? (
            <div className="mt-5"><SignupForm source={`product-${p.slug}`} /></div>
          ) : (
            <BuyButton slug={p.slug} price={p.price} name={p.name} className="mt-5" />
          )}
          <ul className="mt-6 space-y-2 text-sm text-gray-700">
            {p.formats.length > 0 && <li><b>Formats:</b> {p.formats.join(", ")}</li>}
            <li><b>Delivery:</b> email link within a minute of payment, valid {site.downloadDays} days, re-sendable any time</li>
            <li><b>License:</b> use in your own business, edit freely, no resale</li>
          </ul>
        </div>
      </div>

      <div className="grid gap-10 lg:grid-cols-5 mt-12">
        <div className="lg:col-span-3">
          {p.features.length > 0 && (
            <section>
              <h2 className="text-xl font-bold text-navy mb-3">What it does</h2>
              <ul className="space-y-2">
                {p.features.map((f) => <li key={f} className="flex gap-2 text-gray-800"><span className="text-teal font-bold">✓</span><span>{f}</span></li>)}
              </ul>
            </section>
          )}
          <section className="prose mt-10" dangerouslySetInnerHTML={{ __html: p.descriptionHtml }} />
          {p.faq.length > 0 && (
            <section className="mt-12">
              <h2 className="text-xl font-bold text-navy mb-2">Questions</h2>
              <Faq items={p.faq} />
            </section>
          )}
        </div>
        <aside className="lg:col-span-2">
          {p.includes.length > 0 && (
            <div className="rounded-2xl border border-line p-5 bg-sand/60">
              <h2 className="font-semibold text-navy mb-3">What&apos;s in the download</h2>
              <ul className="space-y-2 text-sm text-gray-800">
                {p.includes.map((f) => <li key={f} className="flex gap-2"><FileIcon /><span>{f}</span></li>)}
              </ul>
            </div>
          )}
          {posts.length > 0 && (
            <div className="mt-6">
              <h2 className="font-semibold text-navy mb-3">Read more</h2>
              <ul className="space-y-2 text-sm">
                {posts.map((x) => <li key={x.slug}><Link href={`/blog/${x.slug}`} className="text-teal underline underline-offset-2">{x.title}</Link></li>)}
              </ul>
            </div>
          )}
        </aside>
      </div>

      {related.length > 0 && (
        <section className="mt-16">
          <h2 className="text-xl font-bold text-navy mb-4">Goes well with</h2>
          <div className="grid gap-5 sm:grid-cols-2 lg:grid-cols-3">{related.map((x) => <ProductCard key={x.slug} p={x} />)}</div>
        </section>
      )}
    </article>
  );
}

function FileIcon() {
  return <svg className="h-4 w-4 mt-0.5 shrink-0 text-navy" viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M4 2h8l4 4v12H4z" opacity=".25" /><path d="M12 2v4h4" /></svg>;
}
