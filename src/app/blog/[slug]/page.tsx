import type { Metadata } from "next";
import Link from "next/link";
import { notFound } from "next/navigation";
import { getAllPosts, getPost } from "@/lib/blog";
import { getProduct } from "@/lib/products";
import { site, absUrl } from "@/lib/site";
import { JsonLd } from "@/components/JsonLd";
import { ProductCard } from "@/components/ProductCard";
import { SignupForm } from "@/components/SignupForm";

type Props = { params: Promise<{ slug: string }> };

export function generateStaticParams() {
  return getAllPosts().map((p) => ({ slug: p.slug }));
}

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const { slug } = await params;
  const post = getPost(slug);
  if (!post) return {};
  return {
    title: post.title,
    description: post.description,
    alternates: { canonical: `/blog/${post.slug}` },
    openGraph: { title: post.title, description: post.description, type: "article", publishedTime: post.date, url: absUrl(`/blog/${post.slug}`) },
  };
}

export default async function PostPage({ params }: Props) {
  const { slug } = await params;
  const post = getPost(slug);
  if (!post) notFound();
  const product = post.product ? getProduct(post.product) : null;
  return (
    <article className="container-x py-10 sm:py-14">
      <JsonLd data={{
        "@context": "https://schema.org", "@type": "BlogPosting", headline: post.title, description: post.description,
        datePublished: post.date, dateModified: post.date, url: absUrl(`/blog/${post.slug}`), image: absUrl(`/blog/${post.slug}/opengraph-image`),
        author: { "@type": "Organization", name: site.name }, publisher: { "@type": "Organization", name: site.name, url: site.url },
        mainEntityOfPage: absUrl(`/blog/${post.slug}`),
      }} />
      <div className="max-w-3xl mx-auto">
        <nav className="text-sm text-muted mb-4"><Link href="/blog" className="hover:text-teal">Blog</Link></nav>
        <h1 className="text-3xl sm:text-4xl font-bold text-navy leading-tight">{post.title}</h1>
        <div className="mt-3 text-sm text-muted">{new Date(post.date).toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" })} · {post.readingMinutes} min read</div>
        <div className="prose mt-8" dangerouslySetInnerHTML={{ __html: post.html }} />
        {product && (
          <aside className="mt-12 rounded-2xl border border-line p-5 sm:p-6 bg-sand/60">
            <div className="text-xs font-semibold uppercase tracking-wide text-muted mb-3">The tool for this</div>
            <div className="grid gap-5 sm:grid-cols-2 sm:items-center">
              <ProductCard p={product} />
              <div>
                <h2 className="font-bold text-navy text-lg">{product.name}</h2>
                <p className="mt-1 text-gray-700">{product.tagline}</p>
                <Link href={`/products/${product.slug}`} className="btn btn-primary mt-4">See it · ${product.price}</Link>
              </div>
            </div>
          </aside>
        )}
        <div className="mt-12 rounded-2xl bg-navy text-white p-6">
          <h2 className="text-xl font-bold">Free pricing cheat sheet</h2>
          <p className="mt-1 text-white/80 mb-4">The formula, the 2026 rate ranges, the seven mistakes. Three pages.</p>
          <SignupForm source={`post-${post.slug}`} compact />
        </div>
      </div>
    </article>
  );
}
