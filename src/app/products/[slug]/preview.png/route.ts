import fs from "node:fs";
import path from "node:path";
import { NextResponse } from "next/server";
import { PRODUCTS_DIR, getProduct } from "@/lib/products";
import { ImageResponse } from "next/og";
import { PreviewCard } from "@/lib/og";

export const runtime = "nodejs";

/** Serves products/<slug>/preview.png; falls back to a generated card when no image has been made yet. */
export async function GET(_req: Request, ctx: { params: Promise<{ slug: string }> }) {
  const { slug } = await ctx.params;
  const p = getProduct(slug);
  if (!p) return new NextResponse("Not found", { status: 404 });
  const file = path.join(PRODUCTS_DIR, p.slug, "preview.png");
  if (fs.existsSync(file)) {
    return new NextResponse(new Uint8Array(fs.readFileSync(file)), {
      headers: { "content-type": "image/png", "cache-control": "public, max-age=86400, s-maxage=604800, stale-while-revalidate=86400" },
    });
  }
  return new ImageResponse(PreviewCard({ title: p.name, subtitle: p.tagline, price: p.price, formats: p.formats }), { width: 1200, height: 800 });
}
