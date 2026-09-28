/** One place for everything brand-related. Change these and the whole site follows. */
export const site = {
  name: process.env.NEXT_PUBLIC_SITE_NAME ?? "Route Ready",
  tagline: "Pricing calculators, estimate templates and contracts for home-service businesses.",
  description:
    "Working tools for pool, lawn, cleaning, pressure-washing and pest-control operators: pricing calculators, estimate and invoice templates, route planners, service agreements, maintenance logs and hiring kits. Built by an operator, not an agency.",
  url: (process.env.NEXT_PUBLIC_SITE_URL ?? "http://localhost:3000").replace(/\/$/, ""),
  ownerEmail: process.env.OWNER_EMAIL ?? "",
  fromEmail: process.env.EMAIL_FROM ?? "Route Ready <onboarding@resend.dev>",
  supportEmail: process.env.SUPPORT_EMAIL ?? process.env.OWNER_EMAIL ?? "",
  twitter: "",
  industries: ["pool", "landscaping", "cleaning", "pressure-washing", "pest-control"] as const,
  industryLabels: {
    pool: "Pool service",
    landscaping: "Lawn & landscape",
    cleaning: "House cleaning",
    "pressure-washing": "Pressure washing",
    "pest-control": "Pest control",
  } as Record<string, string>,
  categoryLabels: {
    pricing: "Pricing",
    estimates: "Estimates & invoices",
    scheduling: "Scheduling & routes",
    contracts: "Contracts & forms",
    operations: "Operations",
    hiring: "Hiring",
    startup: "Starting out",
  } as Record<string, string>,
  downloadDays: 7,
};

export function absUrl(path: string) {
  return `${site.url}${path.startsWith("/") ? path : `/${path}`}`;
}
