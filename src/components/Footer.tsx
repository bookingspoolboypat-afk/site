import Link from "next/link";
import { site } from "@/lib/site";

export function Footer() {
  return (
    <footer className="mt-20 border-t border-line bg-sand">
      <div className="container-x py-10 grid gap-8 sm:grid-cols-3 text-sm">
        <div>
          <div className="font-bold text-navy text-base">{site.name}</div>
          <p className="mt-2 text-muted max-w-xs">{site.tagline}</p>
          <p className="mt-3 text-muted">Built by a working pool-service operator.</p>
        </div>
        <div className="grid grid-cols-2 gap-6 sm:col-span-2 sm:grid-cols-3">
          <div>
            <div className="font-semibold mb-2">Shop</div>
            <ul className="space-y-1.5 text-muted">
              <li><Link href="/#tools" className="hover:text-teal">All tools</Link></li>
              <li><Link href="/free" className="hover:text-teal">Free pricing cheat sheet</Link></li>
              <li><Link href="/resend-my-link" className="hover:text-teal">Resend my download link</Link></li>
              <li><Link href="/blog" className="hover:text-teal">Blog</Link></li>
            </ul>
          </div>
          <div>
            <div className="font-semibold mb-2">Company</div>
            <ul className="space-y-1.5 text-muted">
              <li><Link href="/about" className="hover:text-teal">About</Link></li>
              {site.supportEmail && <li><a href={`mailto:${site.supportEmail}`} className="hover:text-teal">Contact</a></li>}
            </ul>
          </div>
          <div>
            <div className="font-semibold mb-2">Legal</div>
            <ul className="space-y-1.5 text-muted">
              <li><Link href="/terms" className="hover:text-teal">Terms</Link></li>
              <li><Link href="/privacy" className="hover:text-teal">Privacy</Link></li>
              <li><Link href="/refunds" className="hover:text-teal">Refund policy</Link></li>
            </ul>
          </div>
        </div>
      </div>
      <div className="container-x pb-8 text-xs text-muted">© {new Date().getFullYear()} {site.name}. Templates are for use in your own business, not for resale.</div>
    </footer>
  );
}
