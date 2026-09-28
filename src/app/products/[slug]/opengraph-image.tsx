import { ImageResponse } from "next/og";
import { getProduct } from "@/lib/products";
import { PreviewCard } from "@/lib/og";
import { site } from "@/lib/site";

export const alt = "Product preview";
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

export default async function Image({ params }: { params: Promise<{ slug: string }> }) {
  const { slug } = await params;
  const p = getProduct(slug);
  return new ImageResponse(PreviewCard({ title: p?.name ?? site.name, subtitle: p?.tagline, price: p?.price, formats: p?.formats ?? [] }), size);
}
