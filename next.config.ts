import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  // Product files live outside public/ so they are never web-accessible without a signed link.
  // These globs make sure Vercel bundles them with the routes that read them.
  outputFileTracingIncludes: {
    "/api/download/[token]": ["./products/**/*"],
    "/products/[slug]/preview.png": ["./products/**/*"],
    "/api/checkout": ["./products/**/product.md"],
    "/api/webhooks/stripe": ["./products/**/product.md"],
    "/api/cron/sequence": ["./products/**/product.md"],
    "/api/cron/weekly-report": ["./products/**/product.md", "./content/**/*"],
    "/api/subscribe": ["./products/**/product.md"],
    "/api/resend-link": ["./products/**/product.md"],
    "/thank-you": ["./products/**/product.md"],
  },
  poweredByHeader: false,
  async headers() {
    return [{ source: "/(.*)", headers: [
      { key: "X-Content-Type-Options", value: "nosniff" },
      { key: "X-Frame-Options", value: "SAMEORIGIN" },
      { key: "Referrer-Policy", value: "strict-origin-when-cross-origin" },
    ] }];
  },
};

export default nextConfig;
