import Link from "next/link";
import { site } from "@/lib/site";

export function Header() {
  return (
    <header className="border-b border-line bg-white/95 backdrop-blur sticky top-0 z-30">
      <div className="container-x flex h-14 items-center justify-between gap-4">
        <Link href="/" className="flex items-center gap-2 font-bold text-navy text-lg tracking-tight">
          <Logo />
          {site.name}
        </Link>
        <nav className="flex items-center gap-4 sm:gap-6 text-sm font-medium">
          <Link href="/#tools" className="hover:text-teal">Tools</Link>
          <Link href="/blog" className="hover:text-teal">Blog</Link>
          <Link href="/about" className="hover:text-teal hidden sm:inline">About</Link>
          <Link href="/free" className="btn btn-primary !py-1.5 !px-3 text-sm">Free cheat sheet</Link>
        </nav>
      </div>
    </header>
  );
}

export function Logo({ size = 26 }: { size?: number }) {
  return (
    <svg width={size} height={size} viewBox="0 0 32 32" aria-hidden="true">
      <rect width="32" height="32" rx="8" fill="#1f3a5f" />
      <path d="M8 21 L14 11 L18 17 L21 13 L25 21" fill="none" stroke="#5ed3c1" strokeWidth="2.6" strokeLinecap="round" strokeLinejoin="round" />
      <circle cx="8" cy="21" r="2" fill="#fff" /><circle cx="25" cy="21" r="2" fill="#fff" />
    </svg>
  );
}
