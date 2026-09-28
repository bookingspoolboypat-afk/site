import { createElement as e } from "react";
import { site } from "./site";

/** Shared card used for OG images and as the fallback product preview. Plain createElement so it works in route handlers. */
export function PreviewCard({ title, subtitle, price, formats = [], kicker }: { title: string; subtitle?: string; price?: number; formats?: string[]; kicker?: string }) {
  return e(
    "div",
    { style: { width: "100%", height: "100%", display: "flex", flexDirection: "column", justifyContent: "space-between", padding: 64, background: "linear-gradient(135deg,#1f3a5f 0%,#16294a 100%)", color: "#fff", fontFamily: "sans-serif" } },
    e("div", { style: { display: "flex", alignItems: "center", gap: 14, fontSize: 28, fontWeight: 700, color: "#5ed3c1" } }, kicker ?? site.name),
    e(
      "div",
      { style: { display: "flex", flexDirection: "column", gap: 18 } },
      e("div", { style: { fontSize: title.length > 40 ? 58 : 68, fontWeight: 800, lineHeight: 1.08, letterSpacing: -1 } }, title),
      subtitle ? e("div", { style: { fontSize: 30, color: "rgba(255,255,255,.8)", lineHeight: 1.3 } }, subtitle) : null,
    ),
    e(
      "div",
      { style: { display: "flex", alignItems: "center", gap: 14 } },
      ...formats.map((f) => e("div", { key: f, style: { fontSize: 22, padding: "8px 18px", borderRadius: 999, background: "rgba(255,255,255,.12)", border: "1px solid rgba(255,255,255,.25)" } }, f)),
      e("div", { style: { flex: 1 } }),
      price !== undefined ? e("div", { style: { fontSize: 44, fontWeight: 800, color: "#5ed3c1" } }, price === 0 ? "Free" : `$${price}`) : null,
    ),
  );
}
