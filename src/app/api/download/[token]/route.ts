import fs from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { NextResponse } from "next/server";
import { readDownloadToken } from "@/lib/download";
import { getProduct, productFilesDir } from "@/lib/products";
import { logEvent } from "@/lib/db";

export const runtime = "nodejs";

export async function GET(_req: Request, ctx: { params: Promise<{ token: string }> }) {
  const { token } = await ctx.params;
  const claims = readDownloadToken(token);
  if (!claims) {
    return new NextResponse(expiredPage(), { status: 410, headers: { "content-type": "text/html; charset=utf-8" } });
  }
  const product = getProduct(claims.p);
  if (!product) return NextResponse.json({ error: "Product no longer exists" }, { status: 404 });

  const dir = productFilesDir(product.slug);
  const zip = new JSZip();
  for (const f of fs.readdirSync(dir)) {
    if (f.startsWith(".")) continue;
    zip.file(f, fs.readFileSync(path.join(dir, f)));
  }
  zip.file(
    "LICENSE.txt",
    `${product.name}\n\nLicensed to ${claims.e} for use in their own business.\nYou may edit and reuse these files for your company. You may not resell, share or redistribute them.\n\nLost this file? Get a fresh link at ${process.env.NEXT_PUBLIC_SITE_URL ?? ""}/resend-my-link\n`,
  );
  const buf = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 } });
  await logEvent("info", "download", `${product.slug} → ${claims.e}`, { order: claims.o });
  const filename = `${product.slug}.zip`;
  return new NextResponse(new Uint8Array(buf), {
    headers: {
      "content-type": "application/zip",
      "content-disposition": `attachment; filename="${filename}"`,
      "content-length": String(buf.length),
      "cache-control": "private, no-store",
    },
  });
}

function expiredPage() {
  const site = process.env.NEXT_PUBLIC_SITE_URL ?? "";
  return `<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>Link expired</title>
<body style="font-family:system-ui;max-width:32rem;margin:4rem auto;padding:0 1rem;line-height:1.5">
<h1>This download link has expired</h1><p>Links work for 7 days. No problem: enter the email you bought with and a fresh link is sent immediately.</p>
<p><a href="${site}/resend-my-link" style="display:inline-block;background:#1e8a7a;color:#fff;padding:.7rem 1.2rem;border-radius:.5rem;text-decoration:none;font-weight:600">Resend my link</a></p></body>`;
}
