/**
 * Tiny database layer. Production: Postgres via DATABASE_URL (Neon through Vercel works).
 * Local/dev with no DATABASE_URL: an embedded PGlite database in .data/ so everything
 * runs with zero setup. Same SQL either way.
 */
import "server-only";

type Row = Record<string, unknown>;
type Query = <T extends Row = Row>(text: string, params?: unknown[]) => Promise<T[]>;

const SCHEMA = `
CREATE TABLE IF NOT EXISTS orders (
  id TEXT PRIMARY KEY,
  email TEXT NOT NULL,
  product_slug TEXT NOT NULL,
  product_name TEXT NOT NULL,
  amount_cents INTEGER NOT NULL DEFAULT 0,
  tax_cents INTEGER NOT NULL DEFAULT 0,
  currency TEXT NOT NULL DEFAULT 'usd',
  country TEXT,
  payment_intent TEXT,
  status TEXT NOT NULL DEFAULT 'paid',
  livemode BOOLEAN NOT NULL DEFAULT FALSE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  delivered_at TIMESTAMPTZ
);
CREATE INDEX IF NOT EXISTS orders_email_idx ON orders (LOWER(email));
CREATE INDEX IF NOT EXISTS orders_created_idx ON orders (created_at);

CREATE TABLE IF NOT EXISTS subscribers (
  id SERIAL PRIMARY KEY,
  email TEXT NOT NULL UNIQUE,
  source TEXT,
  status TEXT NOT NULL DEFAULT 'active',
  step INTEGER NOT NULL DEFAULT 0,
  next_send_at TIMESTAMPTZ,
  token TEXT NOT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS events (
  id SERIAL PRIMARY KEY,
  level TEXT NOT NULL,
  source TEXT NOT NULL,
  message TEXT NOT NULL,
  detail TEXT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS events_created_idx ON events (created_at);

CREATE TABLE IF NOT EXISTS email_log (
  id SERIAL PRIMARY KEY,
  to_email TEXT NOT NULL,
  kind TEXT NOT NULL,
  ref TEXT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS email_log_kind_idx ON email_log (kind, created_at);

CREATE TABLE IF NOT EXISTS pageviews (
  day DATE NOT NULL,
  path TEXT NOT NULL,
  count INTEGER NOT NULL DEFAULT 0,
  PRIMARY KEY (day, path)
);
`;

declare global {
  // eslint-disable-next-line no-var
  var __db: Promise<Query> | undefined;
}

async function connect(): Promise<Query> {
  let query: Query;
  if (process.env.DATABASE_URL) {
    const postgres = (await import("postgres")).default;
    const sql = postgres(process.env.DATABASE_URL, { max: 3, prepare: false, idle_timeout: 20 });
    query = async (text, params = []) => (await sql.unsafe(text, params as never[])) as never;
    await sql.unsafe(SCHEMA); // multi-statement text is fine over the simple protocol
    return query;
  } else {
    const { PGlite } = await import("@electric-sql/pglite");
    const path = await import("node:path");
    const fs = await import("node:fs");
    const dir = process.env.PGLITE_DIR ?? path.join(process.cwd(), ".data", "pglite");
    fs.mkdirSync(dir, { recursive: true });
    const pg = new PGlite(dir);
    await pg.waitReady;
    query = async (text, params = []) => (await pg.query(text, params)).rows as never;
    await pg.exec(SCHEMA);
    return query;
  }
}

export async function db(): Promise<Query> {
  if (!globalThis.__db) {
    globalThis.__db = connect().catch((e) => {
      globalThis.__db = undefined; // don't cache a failed connection
      throw e;
    });
  }
  return globalThis.__db;
}

export async function q<T extends Row = Row>(text: string, params?: unknown[]): Promise<T[]> {
  return (await db())<T>(text, params);
}

export async function one<T extends Row = Row>(text: string, params?: unknown[]): Promise<T | null> {
  const rows = await q<T>(text, params);
  return rows[0] ?? null;
}

export async function logEvent(level: "info" | "warn" | "error", source: string, message: string, detail?: unknown) {
  try {
    await q("INSERT INTO events (level, source, message, detail) VALUES ($1, $2, $3, $4)", [
      level,
      source,
      message.slice(0, 500),
      detail === undefined ? null : JSON.stringify(detail).slice(0, 4000),
    ]);
  } catch (e) {
    console.error("logEvent failed", e);
  }
}
