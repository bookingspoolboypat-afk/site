import { ImageResponse } from "next/og";
import { getPost } from "@/lib/blog";
import { PreviewCard } from "@/lib/og";
import { site } from "@/lib/site";

export const alt = "Blog post";
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

export default async function Image({ params }: { params: Promise<{ slug: string }> }) {
  const { slug } = await params;
  const post = getPost(slug);
  return new ImageResponse(PreviewCard({ title: post?.title ?? site.name, subtitle: post?.description, kicker: `${site.name} · Blog` }), size);
}
