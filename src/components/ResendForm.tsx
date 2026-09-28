"use client";
import { useState } from "react";

export function ResendForm() {
  const [email, setEmail] = useState("");
  const [state, setState] = useState<"idle" | "busy" | "done" | "error">("idle");
  const [msg, setMsg] = useState("");
  async function submit(e: React.FormEvent) {
    e.preventDefault(); setState("busy");
    try {
      const r = await fetch("/api/resend-link", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ email }) });
      const data = await r.json();
      if (!r.ok) throw new Error(data.error ?? "Try again");
      setState("done");
    } catch (err) { setMsg(err instanceof Error ? err.message : "Try again"); setState("error"); }
  }
  if (state === "done")
    return <p className="rounded-xl bg-teal/10 border border-teal/30 p-4 text-navy">If that email has purchases, fresh links are on their way. Give it a minute and check spam. Still nothing? The purchase may be under a different email address.</p>;
  return (
    <form onSubmit={submit} className="flex flex-col sm:flex-row gap-2 max-w-md">
      <input className="input" type="email" required placeholder="Email you bought with" value={email} onChange={(e) => setEmail(e.target.value)} aria-label="Email address" />
      <button className="btn btn-primary whitespace-nowrap" disabled={state === "busy"}>{state === "busy" ? "Sending…" : "Resend links"}</button>
      {state === "error" && <p className="text-sm text-red-600">{msg}</p>}
    </form>
  );
}
