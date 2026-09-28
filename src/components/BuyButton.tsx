"use client";
import { useState } from "react";

export function BuyButton({ slug, price, name, className = "" }: { slug: string; price: number; name: string; className?: string }) {
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  async function buy() {
    setBusy(true); setError(null);
    try {
      const r = await fetch("/api/checkout", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ slug }) });
      const data = await r.json();
      if (!r.ok || !data.url) throw new Error(data.error ?? "Checkout failed");
      window.location.href = data.url;
    } catch (e) {
      setError(e instanceof Error ? e.message : "Checkout failed");
      setBusy(false);
    }
  }
  return (
    <div className={className}>
      <button onClick={buy} disabled={busy} className="btn btn-primary w-full sm:w-auto text-base" aria-label={`Buy ${name} for $${price}`}>
        {busy ? "Opening secure checkout…" : `Buy now · $${price}`}
      </button>
      <p className="mt-2 text-xs text-muted">Secure checkout by Stripe. Instant email delivery. Tax calculated at checkout.</p>
      {error && <p className="mt-2 text-sm text-red-600">{error}</p>}
    </div>
  );
}
