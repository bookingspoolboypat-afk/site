import { ImageResponse } from "next/og";
import { createElement as e } from "react";
export const size = { width: 64, height: 64 };
export const contentType = "image/png";
export default function Icon() {
  return new ImageResponse(
    e("div", { style: { width: "100%", height: "100%", display: "flex", alignItems: "center", justifyContent: "center", background: "#1f3a5f", borderRadius: 14 } },
      e("svg", { width: 44, height: 44, viewBox: "0 0 32 32" },
        e("path", { d: "M8 21 L14 11 L18 17 L21 13 L25 21", fill: "none", stroke: "#5ed3c1", strokeWidth: 2.6, strokeLinecap: "round", strokeLinejoin: "round" }),
        e("circle", { cx: 8, cy: 21, r: 2, fill: "#fff" }), e("circle", { cx: 25, cy: 21, r: 2, fill: "#fff" }))),
    size);
}
