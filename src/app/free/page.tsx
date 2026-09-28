import type { Metadata } from "next";
import { getFreeProduct } from "@/lib/products";
import { SignupForm } from "@/components/SignupForm";

export const metadata: Metadata = {
  title: "Free home-service pricing cheat sheet",
  description: "The pricing formula with worked examples, 2026 ballpark rates for pool, lawn, cleaning, pressure washing and pest control, and the seven mistakes that keep operators underpaid. Free PDF.",
  alternates: { canonical: "/free" },
};

export default function Free() {
  const free = getFreeProduct();
  return (
    <div className="container-x py-12 sm:py-16">
      <div className="grid gap-10 lg:grid-cols-2 lg:items-center">
        <div>
          <p className="badge mb-4">Free download</p>
          <h1 className="text-3xl sm:text-4xl font-bold text-navy leading-tight">The home-service pricing cheat sheet</h1>
          <p className="mt-4 text-lg text-gray-700">Three pages you&apos;ll actually use:</p>
          <ul className="mt-4 space-y-3 text-gray-800">
            <li className="flex gap-3"><span className="font-bold text-teal">1.</span> The pricing formula (fully loaded labor, overhead per job, materials, target margin) with a worked pool example and a worked pressure-washing example.</li>
            <li className="flex gap-3"><span className="font-bold text-teal">2.</span> 2026 ballpark price ranges for weekly pool service, mowing, house cleaning, driveway and house washing, and quarterly pest control.</li>
            <li className="flex gap-3"><span className="font-bold text-teal">3.</span> The seven pricing mistakes new operators make, and a quick rate-check worksheet.</li>
          </ul>
          <div className="mt-8"><SignupForm source="free-page" /></div>
          <p className="mt-3 text-xs text-muted">You&apos;ll also get five short emails on pricing, estimates, agreements and routing. One click to unsubscribe.</p>
        </div>
        <div className="rounded-2xl border border-line bg-sand aspect-[3/2] relative overflow-hidden">
          {free && <img src={`/products/${free.slug}/preview.png`} alt="Cheat sheet preview" className="absolute inset-0 w-full h-full object-cover" />}
        </div>
      </div>
    </div>
  );
}
