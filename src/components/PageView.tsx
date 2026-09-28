"use client";
import { useEffect } from "react";
import { usePathname } from "next/navigation";

/** First-party page-view beacon for the weekly report. Skips localhost and bots-ish UAs. */
export function PageView() {
  const pathname = usePathname();
  useEffect(() => {
    if (!pathname || location.hostname === "localhost") return;
    if (/bot|crawl|spider|lighthouse|headless/i.test(navigator.userAgent)) return;
    const body = JSON.stringify({ path: pathname });
    if (navigator.sendBeacon) navigator.sendBeacon("/api/pv", new Blob([body], { type: "application/json" }));
    else fetch("/api/pv", { method: "POST", body, headers: { "content-type": "application/json" }, keepalive: true }).catch(() => {});
  }, [pathname]);
  return null;
}
