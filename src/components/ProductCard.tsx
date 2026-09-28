import Link from "next/link";
import Image from "next/image";
import type { Product } from "@/lib/products";
import { formatPrice } from "@/lib/products";

export function ProductCard({ p, priority = false }: { p: Product; priority?: boolean }) {
  return (
    <Link href={`/products/${p.slug}`} className="group flex flex-col rounded-2xl border border-line bg-white overflow-hidden hover:border-navy/40 hover:shadow-md transition">
      <div className="relative aspect-[3/2] bg-sand">
        <Image src={`/products/${p.slug}/preview.png`} alt={`${p.name} preview`} fill sizes="(max-width: 640px) 100vw, (max-width: 1024px) 50vw, 33vw" className="object-cover" priority={priority} unoptimized />
      </div>
      <div className="p-4 flex flex-col gap-2 flex-1">
        <div className="flex items-start justify-between gap-3">
          <h3 className="font-semibold text-navy leading-snug group-hover:text-teal">{p.name}</h3>
          <span className="font-bold whitespace-nowrap">{formatPrice(p.price)}</span>
        </div>
        <p className="text-sm text-muted leading-relaxed">{p.tagline}</p>
        <div className="mt-auto pt-2 flex flex-wrap gap-1.5">{p.formats.map((f) => <span key={f} className="badge">{f}</span>)}</div>
      </div>
    </Link>
  );
}
