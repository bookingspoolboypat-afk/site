import crypto from "node:crypto";

function secret() {
  const s = process.env.DOWNLOAD_SECRET;
  if (!s || s.length < 16) throw new Error("DOWNLOAD_SECRET must be set (at least 16 characters)");
  return s;
}

const b64u = (b: Buffer) => b.toString("base64url");

/** Signed, expiring token: payload.signature (base64url). Stateless, so links work across deploys. */
export function signToken(payload: Record<string, string | number>, ttlSeconds: number) {
  const body = b64u(Buffer.from(JSON.stringify({ ...payload, exp: Math.floor(Date.now() / 1000) + ttlSeconds })));
  const sig = b64u(crypto.createHmac("sha256", secret()).update(body).digest());
  return `${body}.${sig}`;
}

export function verifyToken<T extends Record<string, unknown>>(token: string): (T & { exp: number }) | null {
  const [body, sig] = token.split(".");
  if (!body || !sig) return null;
  const expected = b64u(crypto.createHmac("sha256", secret()).update(body).digest());
  const a = Buffer.from(sig), b = Buffer.from(expected);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
  try {
    const data = JSON.parse(Buffer.from(body, "base64url").toString("utf8"));
    if (typeof data.exp !== "number" || data.exp < Math.floor(Date.now() / 1000)) return null;
    return data;
  } catch {
    return null;
  }
}

export function randomToken(bytes = 24) {
  return crypto.randomBytes(bytes).toString("base64url");
}
