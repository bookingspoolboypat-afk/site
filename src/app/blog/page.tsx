import type { Metadata } from "next";
import Link from "next/link";
import { getAllPosts } from "@/lib/blog";
import { SignupForm } from "@/components/SignupForm";

export const metadata: Metadata = {
  title: "Blog: pricing, estimates, contracts and hiring for home-service businesses",
  description: "Practical articles for pool, lawn, cleaning, pressure-washing and pest-control operators: how to price, quote, schedule, hire and get paid.",
  alternates: { canonical: "/blog" },
};

export default function BlogIndex() {
  const posts = getAllPosts();
  return (
    <div className="container-x py-10 sm:py-14">
      <h1 className="text-3xl sm:text-4xl font-bold text-navy">The blog</h1>
      <p className="mt-2 text-muted max-w-2xl">Short, specific articles on running a home-service business: pricing, estimates, agreements, scheduling and hiring. New posts twice a week.</p>
      <div className="mt-8 grid gap-5 md:grid-cols-2">
        {posts.map((post) => (
          <Link key={post.slug} href={`/blog/${post.slug}`} className="rounded-2xl border border-line p-5 hover:border-navy/40 transition">
            <div className="text-xs text-muted">{new Date(post.date).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" })} · {post.readingMinutes} min read</div>
            <h2 className="mt-2 text-lg font-semibold text-navy leading-snug">{post.title}</h2>
            <p className="mt-2 text-sm text-gray-700">{post.description}</p>
          </Link>
        ))}
        {posts.length === 0 && <p className="text-muted">First posts are on the way.</p>}
      </div>
      <div className="mt-14 rounded-2xl bg-sand p-6 sm:p-8 max-w-2xl">
        <h2 className="text-xl font-bold text-navy">Get the free pricing cheat sheet</h2>
        <p className="mt-1 text-gray-700 mb-4">The pricing formula, 2026 rate ranges, and the seven mistakes that keep operators underpaid.</p>
        <SignupForm source="blog-index" compact />
      </div>
    </div>
  );
}
