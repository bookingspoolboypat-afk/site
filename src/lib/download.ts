import "server-only";
import { site, absUrl } from "./site";
import { signToken, verifyToken } from "./tokens";

export type DownloadClaims = { e: string; p: string; o: string };

/** A 7-day signed link for one order line (email + product + order id). */
export function downloadLink(email: string, productSlug: string, orderId: string, days = site.downloadDays) {
  const token = signToken({ e: email.toLowerCase(), p: productSlug, o: orderId }, days * 86400);
  return absUrl(`/api/download/${token}`);
}

export function readDownloadToken(token: string) {
  return verifyToken<DownloadClaims>(token);
}
