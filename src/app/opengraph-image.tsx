import { ImageResponse } from "next/og";
import { PreviewCard } from "@/lib/og";
import { site } from "@/lib/site";

export const alt = site.name;
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

export default function Image() {
  return new ImageResponse(PreviewCard({ title: "Tools & templates for home-service businesses", subtitle: "Pricing calculators, estimates, contracts, route planners and hiring kits. Built on a real pool route.", formats: ["Excel", "Google Sheets", "Word", "PDF"] }), size);
}
