import fs from "node:fs";
import path from "node:path";
import matter from "gray-matter";

export const PRODUCTS = path.join(process.cwd(), "products");

export type Meta = {
  slug: string; dir: string; name: string; tagline: string; price: number; category: string;
  formats: string[]; industries: string[]; features: string[]; includes: string[]; faq: { q: string; a: string }[];
  keywords: string[]; free: boolean; active: boolean; previewFile?: string; previewSheet?: string; body: string;
};

export function listProducts(): Meta[] {
  return fs.readdirSync(PRODUCTS)
    .filter((d) => !d.startsWith("_") && !d.startsWith(".") && fs.existsSync(path.join(PRODUCTS, d, "product.md")))
    .flatMap((slug) => {
      const dir = path.join(PRODUCTS, slug);
      let data: Record<string, unknown>, content: string;
      try {
        ({ data, content } = matter(fs.readFileSync(path.join(dir, "product.md"), "utf8")));
      } catch (e) {
        console.warn(`skipping products/${slug}: invalid product.md (${(e as Error).message.split("\n")[0]})`);
        return [];
      }
      return {
        slug, dir, name: data.name, tagline: data.tagline, price: Number(data.price ?? 0), category: data.category ?? "",
        formats: data.formats ?? [], industries: data.industries ?? [], features: data.features ?? [], includes: data.includes ?? [],
        faq: data.faq ?? [], keywords: data.keywords ?? [], free: Boolean(data.free), active: data.active !== false,
        previewFile: data.previewFile, previewSheet: data.previewSheet, body: content.trim(),
      } as Meta;
    })
    .sort((a, b) => a.slug.localeCompare(b.slug));
}

export function heroFile(m: Meta): string | null {
  const dir = path.join(m.dir, "files");
  if (!fs.existsSync(dir)) return null;
  const files = fs.readdirSync(dir).filter((f) => !f.startsWith("."));
  if (m.previewFile && files.includes(m.previewFile)) return path.join(dir, m.previewFile);
  // The first entry of `includes` is usually the main file ("Name.xlsx — what it is").
  const first = m.includes[0]?.match(/[\w().-]+\.(xlsx|pdf|docx)/i)?.[0];
  if (first && files.includes(first)) {
    const pdfTwin = first.replace(/\.docx$/i, ".pdf"); // a PDF copy renders without LibreOffice
    return path.join(dir, files.includes(pdfTwin) ? pdfTwin : first);
  }
  for (const ext of [".xlsx", ".pdf", ".docx"]) {
    const f = files.find((x) => x.toLowerCase().endsWith(ext));
    if (f) return path.join(dir, f);
  }
  return null;
}

export function esc(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Greedy word wrap for SVG text. */
export function wrap(text: string, maxChars: number, maxLines = 3): string[] {
  const words = text.split(/\s+/); const lines: string[] = []; let cur = "";
  for (const w of words) {
    if ((cur + " " + w).trim().length > maxChars && cur) { lines.push(cur); cur = w; } else cur = (cur + " " + w).trim();
  }
  if (cur) lines.push(cur);
  if (lines.length > maxLines) { lines.length = maxLines; lines[maxLines - 1] = lines[maxLines - 1].replace(/\s+\S*$/, "") + "…"; }
  return lines;
}
