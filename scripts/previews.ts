/**
 * Generates products/<slug>/preview.png (1200x800) from the product's hero file:
 * a real screenshot of the spreadsheet/document composed on a branded card.
 * Also writes listing-etsy.png (2700x2025) and listing-gumroad.png (1280x720).
 *   npx tsx scripts/previews.ts [--force] [slug ...]
 * Needs LibreOffice (soffice) and Python with openpyxl + pymupdf.
 */
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { execFileSync } from "node:child_process";
import sharp from "sharp";
import { listProducts, heroFile, esc, wrap, type Meta } from "./lib/product-meta";

const args = process.argv.slice(2);
const force = args.includes("--force");
const only = args.filter((a) => !a.startsWith("--"));
const SITE_NAME = process.env.NEXT_PUBLIC_SITE_NAME ?? "Route Ready";

type Layout = { w: number; h: number; pad: number; titleSize: number; subSize: number; shotX: number; shotY: number; shotW: number; badge: number };

async function renderShot(m: Meta, tmpDir: string): Promise<Buffer | null> {
  const file = heroFile(m);
  if (!file) return null;
  const out = path.join(tmpDir, `${m.slug}.png`);
  const argv = ["scripts/render_page.py", file, out, "--zoom", "2.2"];
  if (m.previewSheet) argv.push("--sheet", m.previewSheet);
  try {
    execFileSync("python3", argv, { stdio: ["ignore", "inherit", "inherit"], timeout: 240_000 });
  } catch (e) {
    console.error(`   render failed for ${m.slug}: ${(e as Error).message}`);
    return null;
  }
  return fs.readFileSync(out);
}

async function compose(m: Meta, shot: Buffer | null, L: Layout): Promise<Buffer> {
  const colW = L.shotX - L.pad * 1.6; // text column must stay clear of the screenshot
  const title = wrap(m.name, Math.floor(colW / (L.titleSize * 0.6)), 4);
  const sub = wrap(m.tagline, Math.floor(colW / (L.subSize * 0.53)), 3);
  const lineH = L.titleSize * 1.15;
  const titleY = L.pad + L.badge * 2.6;
  const subY = titleY + title.length * lineH + L.subSize * 0.6;
  const priceY = L.h - L.pad - L.badge * 0.2;
  const badges = m.formats.slice(0, 4);
  let bx = L.pad;
  const badgeSvg = badges.map((f) => {
    const w = f.length * L.badge * 0.58 + L.badge * 1.2;
    const s = `<rect x="${bx}" y="${priceY - L.badge * 1.5}" width="${w}" height="${L.badge * 1.7}" rx="${L.badge * 0.85}" fill="rgba(255,255,255,0.12)" stroke="rgba(255,255,255,0.3)"/><text x="${bx + w / 2}" y="${priceY - L.badge * 0.35}" font-size="${L.badge}" text-anchor="middle" fill="#fff" font-family="DejaVu Sans, Arial, sans-serif">${esc(f)}</text>`;
    bx += w + L.badge * 0.5;
    return s;
  }).join("");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${L.w}" height="${L.h}">
  <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#1f3a5f"/><stop offset="1" stop-color="#132540"/></linearGradient>
  <filter id="sh" x="-10%" y="-10%" width="130%" height="130%"><feDropShadow dx="0" dy="${L.badge * 0.6}" stdDeviation="${L.badge}" flood-color="#000" flood-opacity="0.45"/></filter></defs>
  <rect width="${L.w}" height="${L.h}" fill="url(#g)"/>
  <circle cx="${L.w * 0.9}" cy="${L.h * 0.1}" r="${L.h * 0.5}" fill="#1e8a7a" opacity="0.18"/>
  <text x="${L.pad}" y="${L.pad + L.badge}" font-size="${L.badge * 1.1}" font-weight="700" fill="#5ed3c1" font-family="DejaVu Sans, Arial, sans-serif" letter-spacing="1">${esc(SITE_NAME.toUpperCase())}</text>
  ${title.map((t, i) => `<text x="${L.pad}" y="${titleY + i * lineH + L.titleSize}" font-size="${L.titleSize}" font-weight="800" fill="#fff" font-family="DejaVu Sans, Arial, sans-serif">${esc(t)}</text>`).join("")}
  ${sub.map((t, i) => `<text x="${L.pad}" y="${subY + i * L.subSize * 1.35 + L.subSize}" font-size="${L.subSize}" fill="rgba(255,255,255,0.82)" font-family="DejaVu Sans, Arial, sans-serif">${esc(t)}</text>`).join("")}
  ${badgeSvg}
  <text x="${L.pad}" y="${priceY - L.badge * 5.2}" font-size="${L.badge * 0.95}" fill="rgba(255,255,255,0.7)" font-family="DejaVu Sans, Arial, sans-serif">${m.price > 0 ? "ONE-TIME · INSTANT DOWNLOAD" : "FREE · INSTANT DOWNLOAD"}</text>
  <text x="${L.pad}" y="${priceY - L.badge * 2.4}" font-size="${L.badge * 2.6}" font-weight="800" fill="#5ed3c1" font-family="DejaVu Sans, Arial, sans-serif">${m.price > 0 ? `$${m.price}` : "FREE"}</text>
</svg>`;
  let img = sharp(Buffer.from(svg)).png();
  if (shot) {
    const meta = await sharp(shot).metadata();
    const landscape = (meta.width ?? 0) > (meta.height ?? 0);
    // A landscape sheet scaled to fit is unreadable; zoom into its top-left instead.
    const scale = (landscape ? L.shotW * 1.55 : L.shotW) / (meta.width ?? L.shotW);
    const scaledW = Math.round((meta.width ?? 0) * scale);
    const shotH = Math.round((meta.height ?? 0) * scale);
    const maxH = L.h - L.shotY + Math.round(L.badge * 0.5); // let it run off the bottom slightly
    const rounded = Buffer.from(`<svg width="${L.shotW}" height="${Math.min(shotH, maxH)}"><rect width="${L.shotW}" height="${Math.min(shotH, maxH)}" rx="${L.badge * 0.7}" fill="#fff"/></svg>`);
    const shotImg = await sharp(shot).resize({ width: scaledW }).extract({ left: 0, top: 0, width: L.shotW, height: Math.min(shotH, maxH) })
      .composite([{ input: rounded, blend: "dest-in" }]).png().toBuffer();
    const shadow = Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${L.w}" height="${L.h}"><defs><filter id="b"><feGaussianBlur stdDeviation="${L.badge}"/></filter></defs><rect x="${L.shotX}" y="${L.shotY + L.badge}" width="${L.shotW}" height="${Math.min(shotH, maxH)}" rx="${L.badge}" fill="#000" opacity="0.5" filter="url(#b)"/></svg>`);
    img = sharp(await img.toBuffer()).composite([{ input: shadow, top: 0, left: 0 }, { input: shotImg, top: L.shotY, left: L.shotX }]).png();
  }
  return img.toBuffer();
}

const LAYOUTS: Record<string, Layout> = {
  "preview.png": { w: 1200, h: 800, pad: 56, titleSize: 44, subSize: 21, shotX: 520, shotY: 130, shotW: 720, badge: 17 },
  "listing-etsy.png": { w: 2700, h: 2025, pad: 130, titleSize: 100, subSize: 46, shotX: 1180, shotY: 330, shotW: 1600, badge: 38 },
  "listing-gumroad.png": { w: 1280, h: 720, pad: 56, titleSize: 44, subSize: 20, shotX: 560, shotY: 120, shotW: 760, badge: 17 },
};

async function main() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "previews-"));
  let made = 0;
  for (const m of listProducts()) {
    if (only.length && !only.includes(m.slug)) continue;
    const target = path.join(m.dir, "preview.png");
    if (!force && fs.existsSync(target)) continue;
    console.log(`→ ${m.slug}`);
    const shot = await renderShot(m, tmpDir);
    if (!shot) console.warn(`   no hero file rendered; using text-only card`);
    for (const [name, L] of Object.entries(LAYOUTS)) {
      fs.writeFileSync(path.join(m.dir, name), await compose(m, shot, L));
    }
    made++;
  }
  fs.rmSync(tmpDir, { recursive: true, force: true });
  console.log(made ? `Generated images for ${made} product(s).` : "Nothing to do (use --force to regenerate).");
}
main().catch((e) => { console.error(e); process.exit(1); });
