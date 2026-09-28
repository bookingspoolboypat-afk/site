import fs from "node:fs";
import path from "node:path";
import matter from "gray-matter";
import { marked } from "marked";
import { z } from "zod";

export const PRODUCTS_DIR = path.join(process.cwd(), "products");

const Faq = z.object({ q: z.string(), a: z.string() });
const Frontmatter = z.object({
  name: z.string(),
  tagline: z.string(),
  price: z.number().int().min(0).max(999),
  category: z.string(),
  formats: z.array(z.string()).default([]),
  industries: z.array(z.string()).default([]),
  features: z.array(z.string()).default([]),
  includes: z.array(z.string()).default([]),
  faq: z.array(Faq).default([]),
  keywords: z.array(z.string()).default([]),
  order: z.number().default(100),
  active: z.boolean().default(true),
  free: z.boolean().default(false),
  taxCode: z.string().default("txcd_10000000"),
});

export type Product = z.infer<typeof Frontmatter> & {
  slug: string;
  descriptionMd: string;
  descriptionHtml: string;
  excerpt: string;
  files: { name: string; size: number }[];
  hasPreview: boolean;
};

function loadOne(slug: string): Product | null {
  const dir = path.join(PRODUCTS_DIR, slug);
  const md = path.join(dir, "product.md");
  if (!fs.existsSync(md)) return null;
  const raw = fs.readFileSync(md, "utf8");
  let data: Record<string, unknown>, content: string;
  try {
    ({ data, content } = matter(raw));
  } catch (e) {
    console.error(`products/${slug}/product.md has invalid frontmatter: ${(e as Error).message.split("\n")[0]}`);
    return null;
  }
  const parsed = Frontmatter.safeParse(data);
  if (!parsed.success) {
    console.error(`products/${slug}/product.md is invalid:`, parsed.error.flatten().fieldErrors);
    return null;
  }
  const filesDir = path.join(dir, "files");
  const files = fs.existsSync(filesDir)
    ? fs
        .readdirSync(filesDir)
        .filter((f) => !f.startsWith("."))
        .map((f) => ({ name: f, size: fs.statSync(path.join(filesDir, f)).size }))
    : [];
  const excerpt = content.trim().split(/\n\s*\n/)[0]?.replace(/\s+/g, " ").slice(0, 240) ?? "";
  return {
    ...parsed.data,
    slug,
    descriptionMd: content,
    descriptionHtml: marked.parse(content, { async: false }) as string,
    excerpt,
    files,
    hasPreview: fs.existsSync(path.join(dir, "preview.png")),
  };
}

let cache: Product[] | null = null;

export function getAllProducts(opts: { includeInactive?: boolean; includeFree?: boolean } = {}): Product[] {
  if (!cache || process.env.NODE_ENV !== "production") {
    cache = fs.existsSync(PRODUCTS_DIR)
      ? fs
          .readdirSync(PRODUCTS_DIR)
          .filter((d) => !d.startsWith("_") && !d.startsWith(".") && fs.statSync(path.join(PRODUCTS_DIR, d)).isDirectory())
          .map(loadOne)
          .filter((p): p is Product => p !== null)
          .sort((a, b) => a.order - b.order || a.name.localeCompare(b.name))
      : [];
  }
  return cache.filter((p) => (opts.includeInactive || p.active) && (opts.includeFree || !p.free));
}

export function getProduct(slug: string): Product | null {
  if (!/^[a-z0-9-]+$/.test(slug)) return null;
  return getAllProducts({ includeInactive: true, includeFree: true }).find((p) => p.slug === slug) ?? null;
}

export function getFreeProduct(): Product | null {
  return getAllProducts({ includeFree: true }).find((p) => p.free) ?? null;
}

export function productFilesDir(slug: string) {
  return path.join(PRODUCTS_DIR, slug, "files");
}

export function formatPrice(price: number) {
  return price === 0 ? "Free" : `$${price}`;
}
