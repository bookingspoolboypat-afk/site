/**
 * Writes products/<slug>/listing-etsy.md and listing-gumroad.md: copy-and-paste listing text
 * for marketplaces, generated from product.md. Images come from scripts/previews.ts.
 *   npx tsx scripts/listings.ts
 */
import fs from "node:fs";
import path from "node:path";
import { listProducts, type Meta } from "./lib/product-meta";

const SITE_NAME = process.env.NEXT_PUBLIC_SITE_NAME ?? "Route Ready";
const SITE_URL = process.env.NEXT_PUBLIC_SITE_URL ?? "https://example.com";
const IND: Record<string, string> = { pool: "Pool Service", landscaping: "Lawn Care", cleaning: "House Cleaning", "pressure-washing": "Pressure Washing", "pest-control": "Pest Control" };

function etsyTitle(m: Meta) {
  const ind = m.industries.length === 1 ? IND[m.industries[0]] : "Home Service";
  const fmt = m.formats.includes("Excel") ? "Excel & Google Sheets" : m.formats.includes("Word") ? "Word & PDF" : m.formats.join(" & ");
  const t = `${m.name} | ${ind} Business Template | ${fmt} | Instant Digital Download`;
  return t.length <= 140 ? t : `${m.name} | ${ind} Template | ${fmt} | Digital Download`.slice(0, 140);
}

function etsyTags(m: Meta) {
  const base = [
    ...m.industries.map((i) => `${IND[i].toLowerCase()} template`),
    ...m.keywords, `${m.category} template`, "small business template", "digital download",
    ...m.formats.map((f) => `${f.toLowerCase()} template`), "service business", "contractor template", "home service",
  ];
  const seen = new Set<string>(); const tags: string[] = [];
  for (const t of base) {
    const c = t.toLowerCase().replace(/[^a-z0-9 ]/g, "").trim().slice(0, 20).trim();
    if (c && !seen.has(c)) { seen.add(c); tags.push(c); }
    if (tags.length === 13) break;
  }
  return tags;
}

function bullets(list: string[]) { return list.map((f) => `• ${f}`).join("\n"); }
function stripMd(s: string) { return s.replace(/\[([^\]]+)\]\([^)]*\)/g, "$1").replace(/[*_`#>]/g, ""); }

function etsy(m: Meta) {
  return `# Etsy listing: ${m.name}

**Title (${etsyTitle(m).length}/140):**
${etsyTitle(m)}

**Price:** $${m.price}  **Category:** Paper & Party Supplies → Paper → Stationery → Design & Templates (or Craft Supplies & Tools → Templates)
**Type:** Digital, instant download. Upload the files from \`files/\` (Etsy allows 5 files, 20 MB each; zip them if there are more).
**Renewal:** Automatic. **Who made it:** I did. **What is it:** A finished product. **When:** 2020-2026.

**Tags (13, ≤20 chars each):**
${etsyTags(m).join(", ")}

**Photos:** use listing-etsy.png as photo 1; add 2-4 screenshots of the actual files (Etsy shows 10 slots).

**Description:**

${m.tagline}

${stripMd(m.body)}

WHAT YOU GET
${bullets(m.includes)}

WHAT IT DOES
${bullets(m.features)}

FORMATS: ${m.formats.join(", ")}. ${m.formats.includes("Excel") ? "Works in Microsoft Excel and Google Sheets (upload to Drive, open with Sheets). No macros." : ""}${m.formats.includes("Word") ? " Editable in Microsoft Word, Google Docs and Pages." : ""}

HOW IT WORKS
After purchase, Etsy makes the files available to download right away from your Purchases page and by email. Open the "Start Here" or "READ-ME" file first.

LICENSE
For use in your own business. Edit freely. Not for resale or redistribution. Templates are not legal, tax or accounting advice.

REFUNDS
Because it's a digital file, Etsy doesn't process returns, but if something doesn't work as described message me within 14 days and I'll make it right.

Made by a working pool-service operator. More tools at ${SITE_URL.replace(/^https?:\/\//, "")}.
`;
}

function gumroad(m: Meta) {
  return `# Gumroad listing: ${m.name}

**Name:** ${m.name}
**Price:** $${m.price} (set "Allow customers to pay what they want" off; enable "Generate license keys" off; enable "Automatically apply sales tax")
**Summary (under the price):** ${m.tagline}
**Cover:** listing-gumroad.png (1280×720). **Thumbnail:** listing-etsy.png cropped square.
**Files:** upload everything in \`files/\` (Gumroad handles the download page and emails).
**Category:** Business & Money → Templates.  **Tags:** ${m.keywords.slice(0, 5).join(", ")}

**Description (Markdown):**

${m.tagline}

${m.body}

### What's in the download
${m.includes.map((f) => `- ${f}`).join("\n")}

### What it does
${m.features.map((f) => `- ${f}`).join("\n")}

**Formats:** ${m.formats.join(", ")}. ${m.formats.includes("Excel") ? "Works in Excel and Google Sheets, no macros." : ""}

**License:** for use in your own business; edit freely; no resale. Not legal, tax or accounting advice.

**Guarantee:** if it doesn't do what this page says, email within 14 days for a full refund.

Made by a working pool-service operator at ${SITE_NAME}.
`;
}

let n = 0;
for (const m of listProducts()) {
  if (m.free) continue;
  fs.writeFileSync(path.join(m.dir, "listing-etsy.md"), etsy(m));
  fs.writeFileSync(path.join(m.dir, "listing-gumroad.md"), gumroad(m));
  n++;
}
console.log(`Wrote Etsy and Gumroad listings for ${n} product(s).`);
