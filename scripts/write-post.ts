/**
 * Writes one SEO blog post with the Claude API and saves it to content/blog/.
 * Run by .github/workflows/blog.yml twice a week; also fine to run by hand:
 *   ANTHROPIC_API_KEY=... npx tsx scripts/write-post.ts [--keyword "..."] [--dry-run]
 */
import fs from "node:fs";
import path from "node:path";
import Anthropic from "@anthropic-ai/sdk";
import { zodOutputFormat } from "@anthropic-ai/sdk/helpers/zod";
import matter from "gray-matter";
import { z } from "zod";

const ROOT = process.cwd();
const KEYWORDS = path.join(ROOT, "content", "keywords.json");
const BLOG = path.join(ROOT, "content", "blog");
const PRODUCTS = path.join(ROOT, "products");
const SITE_NAME = process.env.NEXT_PUBLIC_SITE_NAME ?? "Route Ready";
const MODEL = process.env.BLOG_MODEL ?? "claude-opus-5";

type Keyword = { keyword: string; product: string; intent: string; used: boolean; usedAt?: string };

const args = process.argv.slice(2);
const dryRun = args.includes("--dry-run");
const forcedKeyword = args.includes("--keyword") ? args[args.indexOf("--keyword") + 1] : undefined;

function loadKeywords(): { data: { keywords: Keyword[] } & Record<string, unknown>; pick: Keyword } {
  const data = JSON.parse(fs.readFileSync(KEYWORDS, "utf8"));
  const list: Keyword[] = data.keywords;
  let pick = forcedKeyword ? list.find((k) => k.keyword === forcedKeyword) : undefined;
  if (forcedKeyword && !pick) pick = { keyword: forcedKeyword, product: "", intent: "general", used: false };
  if (!pick) pick = list.find((k) => !k.used);
  if (!pick) {
    // Everything has been written once: recycle the oldest with a new angle.
    pick = [...list].sort((a, b) => (a.usedAt ?? "").localeCompare(b.usedAt ?? ""))[0];
  }
  if (!pick) throw new Error("No keywords in content/keywords.json");
  return { data, pick };
}

function loadProduct(slug: string) {
  const file = path.join(PRODUCTS, slug, "product.md");
  if (!slug || !fs.existsSync(file)) return null;
  let data: Record<string, unknown>, content: string;
  try {
    ({ data, content } = matter(fs.readFileSync(file, "utf8")));
  } catch {
    return null;
  }
  return { slug, name: data.name as string, tagline: data.tagline as string, price: data.price as number, features: (data.features ?? []) as string[], description: content.trim().slice(0, 1200) };
}

function existingPosts() {
  if (!fs.existsSync(BLOG)) return [];
  return fs.readdirSync(BLOG).filter((f) => f.endsWith(".md")).map((f) => {
    const { data } = matter(fs.readFileSync(path.join(BLOG, f), "utf8"));
    return { slug: f.replace(/\.md$/, ""), title: String(data.title ?? ""), product: data.product as string | undefined, keyword: data.keyword as string | undefined };
  });
}

function allProducts() {
  return fs.readdirSync(PRODUCTS).filter((d) => !d.startsWith("_") && fs.existsSync(path.join(PRODUCTS, d, "product.md"))).map((d) => loadProduct(d)).filter((p): p is NonNullable<typeof p> => p !== null && p.price > 0);
}

const Post = z.object({
  title: z.string().describe("Headline, 50-70 characters, contains the keyword naturally, no clickbait"),
  description: z.string().describe("Meta description, 140-160 characters, specific and useful"),
  slug: z.string().describe("URL slug: lowercase words joined by hyphens, 3-8 words, no stop-word padding"),
  tags: z.array(z.string()).describe("2-4 short tags, e.g. pricing, pool, hiring"),
  body_markdown: z.string().describe("The article body in Markdown. No H1 (the title is rendered separately). Use ## and ### headings. 900-1400 words."),
});

async function main() {
  const { data, pick } = loadKeywords();
  const product = loadProduct(pick.product);
  const posts = existingPosts();
  const sameTopic = posts.filter((p) => p.keyword === pick.keyword || (product && p.product === product.slug));
  const catalog = allProducts();
  const today = new Date().toISOString().slice(0, 10);

  const system = `You write for the blog of ${SITE_NAME}, a small store selling spreadsheets, templates and checklists to owners of home-service businesses (pool service, lawn and landscape, house cleaning, pressure washing, pest control). The author is a working pool-route owner; write in that voice: first person, direct, specific, practical, no hype, no filler, no generic "in today's fast-paced world" openers. Use real numbers and worked examples with 2026 US prices. Short paragraphs. Plain English a busy operator can skim on a phone.

Rules:
- The article must genuinely answer the search intent behind the keyword in the first 150 words, then go deeper.
- Use the keyword naturally in the title, once in the first paragraph, and in one ## heading. Never stuff it.
- Include one Markdown table or a numbered step list where it helps.
- Mention the matching product once, naturally, near the end, as the tool the author built for exactly this problem, with a Markdown link to its page path. Do not mention price. Do not oversell.
- Add one or two links to other relevant posts on this site if any are listed, using their paths.
- No made-up statistics or studies. If you give a price range, call it a ballpark that varies by market.
- Never write an H1; the site renders the title. Start directly with the first paragraph.
- Avoid em-dashes. Do not end with a generic "Conclusion" heading; end with a short, concrete next step.`;

  const user = `Write a blog post.

Target keyword: "${pick.keyword}"
Search intent: ${pick.intent}
Date: ${today}

Product to link (path /products/${product?.slug ?? "n/a"}):
${product ? `Name: ${product.name}\nWhat it is: ${product.tagline}\nFeatures:\n${product.features.map((f) => `- ${f}`).join("\n")}\nDescription: ${product.description}` : "None. Do not link a product."}

Other products on the site (link only if truly relevant, by path /products/<slug>):
${catalog.map((p) => `- ${p.slug}: ${p.name}`).join("\n")}

Existing posts (do not duplicate their angle; you may link to them by path /blog/<slug>):
${posts.length ? posts.map((p) => `- /blog/${p.slug}: ${p.title}`).join("\n") : "- none yet"}
${sameTopic.length ? `\nThese posts already cover this product or keyword, so take a clearly different angle:\n${sameTopic.map((p) => `- ${p.title}`).join("\n")}` : ""}`;

  const client = new Anthropic();
  const response = await client.messages.parse({
    model: MODEL,
    max_tokens: 16000,
    system,
    messages: [{ role: "user", content: user }],
    output_config: { format: zodOutputFormat(Post) },
  });
  if (response.stop_reason === "refusal") throw new Error(`Model refused: ${response.stop_details?.explanation ?? "no explanation"}`);
  const post = response.parsed_output;
  if (!post) throw new Error("Could not parse the model output");

  let slug = post.slug.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
  if (posts.some((p) => p.slug === slug)) slug = `${slug}-${today.replace(/-/g, "")}`;
  const words = post.body_markdown.split(/\s+/).length;
  if (words < 600) throw new Error(`Post too short (${words} words)`);
  if (/^#\s/m.test(post.body_markdown)) post.body_markdown = post.body_markdown.replace(/^#\s.*\n+/m, "");
  if (product && !post.body_markdown.includes(`/products/${product.slug}`)) {
    post.body_markdown += `\n\nIf you'd rather not build this yourself, I put the whole thing into the [${product.name}](/products/${product.slug}).`;
  }

  const file = matter.stringify(post.body_markdown.trim() + "\n", {
    title: post.title,
    description: post.description,
    date: today,
    ...(product ? { product: product.slug } : {}),
    keyword: pick.keyword,
    tags: post.tags,
  });

  console.log(`Model: ${response.model}; tokens in/out: ${response.usage.input_tokens}/${response.usage.output_tokens}`);
  console.log(`Title: ${post.title}\nSlug: ${slug}\nWords: ${words}`);
  if (dryRun) { console.log("\n--- dry run, not saved ---\n" + file.slice(0, 1500)); return; }

  fs.mkdirSync(BLOG, { recursive: true });
  fs.writeFileSync(path.join(BLOG, `${slug}.md`), file);
  pick.used = true; pick.usedAt = today;
  fs.writeFileSync(KEYWORDS, JSON.stringify(data, null, 2) + "\n");
  fs.appendFileSync(process.env.GITHUB_OUTPUT ?? "/dev/null", `slug=${slug}\ntitle=${post.title.replace(/\n/g, " ")}\n`);
  console.log(`Saved content/blog/${slug}.md`);
}

main().catch((e) => {
  if (e instanceof Anthropic.RateLimitError) console.error("Rate limited; the next scheduled run will try again.");
  else if (e instanceof Anthropic.AuthenticationError) console.error("ANTHROPIC_API_KEY is missing or invalid.");
  else if (e instanceof Anthropic.APIError) console.error(`Claude API error ${e.status}: ${e.message}`);
  else console.error(e);
  process.exit(1);
});
