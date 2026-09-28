"use client";
import { useState } from "react";

export function SignupForm({ source = "site", compact = false, cta = "Send me the cheat sheet" }: { source?: string; compact?: boolean; cta?: string }) {
  const [email, setEmail] = useState("");
  const [state, setState] = useState<"idle" | "busy" | "done" | "error">("idle");
  const [msg, setMsg] = useState("");
  async function submit(e: React.FormEvent<HTMLFormElement>) {
    e.preventDefault();
    setState("busy");
    const fd = new FormData(e.currentTarget);
    try {
      const r = await fetch("/api/subscribe", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ email, source, website: fd.get("website") }),
      });
      const data = await r.json();
      if (!r.ok) throw new Error(data.error ?? "Try again");
      setState("done");
    } catch (err) {
      setMsg(err instanceof Error ? err.message : "Try again"); setState("error");
    }
  }
  if (state === "done")
    return <p className="rounded-xl bg-teal/10 border border-teal/30 p-4 text-navy font-medium">Check your inbox. The download link is on its way (look in spam or promotions if it isn&apos;t there in a minute).</p>;
  return (
    <form onSubmit={submit} className={compact ? "flex flex-col sm:flex-row gap-2" : "flex flex-col gap-2 max-w-md"}>
      <input type="text" name="website" tabIndex={-1} autoComplete="off" className="hidden" aria-hidden="true" />
      <input className="input" type="email" required placeholder="you@yourcompany.com" value={email} onChange={(e) => setEmail(e.target.value)} aria-label="Email address" />
      <button className="btn btn-navy whitespace-nowrap" disabled={state === "busy"}>{state === "busy" ? "Sending…" : cta}</button>
      {state === "error" && <p className="text-sm text-red-600 sm:basis-full">{msg}</p>}
    </form>
  );
}
