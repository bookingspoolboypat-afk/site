import fs from "node:fs";
import path from "node:path";
import matter from "gray-matter";
import { marked } from "marked";
import { z } from "zod";

export const BLOG_DIR = path.join(process.cwd(), "content", "blog");

const Frontmatter = z.object({
  title: z.string(),
  description: z.string(),
  date: z.union([z.string(), z.date()]).transform((d) => new Date(d).toISOString().slice(0, 10)),
  product: z.string().optional(),
  keyword: z.string().optional(),
  tags: z.array(z.string()).default([]),
  draft: z.boolean().default(false),
});

export type Post = z.infer<typeof Frontmatter> & {
  slug: string;
  html: string;
  readingMinutes: number;
};

function loadOne(file: string): Post | null {
  const slug = file.replace(/\.md$/, "");
  const raw = fs.readFileSync(path.join(BLOG_DIR, file), "utf8");
  const { data, content } = matter(raw);
  const parsed = Frontmatter.safeParse(data);
  if (!parsed.success) {
    console.error(`content/blog/${file} is invalid:`, parsed.error.flatten().fieldErrors);
    return null;
  }
  const words = content.split(/\s+/).length;
  return {
    ...parsed.data,
    slug,
    html: marked.parse(content, { async: false }) as string,
    readingMinutes: Math.max(1, Math.round(words / 220)),
  };
}

export function getAllPosts(): Post[] {
  if (!fs.existsSync(BLOG_DIR)) return [];
  return fs
    .readdirSync(BLOG_DIR)
    .filter((f) => f.endsWith(".md"))
    .map(loadOne)
    .filter((p): p is Post => p !== null && !p.draft)
    .sort((a, b) => (a.date < b.date ? 1 : -1));
}

export function getPost(slug: string): Post | null {
  if (!/^[a-z0-9-]+$/.test(slug)) return null;
  const file = path.join(BLOG_DIR, `${slug}.md`);
  if (!fs.existsSync(file)) return null;
  return loadOne(`${slug}.md`);
}

export function getPostsForProduct(productSlug: string, limit = 3): Post[] {
  return getAllPosts().filter((p) => p.product === productSlug).slice(0, limit);
}
