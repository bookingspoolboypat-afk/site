import type { MetadataRoute } from "next";
import { getAllProducts } from "@/lib/products";
import { getAllPosts } from "@/lib/blog";
import { absUrl } from "@/lib/site";

export default function sitemap(): MetadataRoute.Sitemap {
  const now = new Date();
  return [
    { url: absUrl("/"), lastModified: now, changeFrequency: "weekly", priority: 1 },
    { url: absUrl("/free"), lastModified: now, changeFrequency: "monthly", priority: 0.8 },
    { url: absUrl("/blog"), lastModified: now, changeFrequency: "weekly", priority: 0.7 },
    { url: absUrl("/about"), lastModified: now, changeFrequency: "yearly", priority: 0.4 },
    { url: absUrl("/resend-my-link"), lastModified: now, changeFrequency: "yearly", priority: 0.2 },
    ...["/terms", "/privacy", "/refunds"].map((p) => ({ url: absUrl(p), lastModified: now, changeFrequency: "yearly" as const, priority: 0.2 })),
    ...getAllProducts().map((p) => ({ url: absUrl(`/products/${p.slug}`), lastModified: now, changeFrequency: "monthly" as const, priority: 0.9 })),
    ...getAllPosts().map((p) => ({ url: absUrl(`/blog/${p.slug}`), lastModified: new Date(p.date), changeFrequency: "monthly" as const, priority: 0.6 })),
  ];
}
