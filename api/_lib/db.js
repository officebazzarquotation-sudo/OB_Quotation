import { neon } from "@neondatabase/serverless";

export function normKey(value) {
  return String(value ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

export function normPhone(value) {
  const digits = String(value ?? "").replace(/\D/g, "");
  return digits.length >= 7 ? digits.slice(-10) : "";
}

export function safeJsonParse(str) {
  try {
    return JSON.parse(str);
  } catch {
    return null;
  }
}

export function readBody(req) {
  if (!req.body) return null;
  return typeof req.body === "string" ? safeJsonParse(req.body) : req.body;
}

export function getSql() {
  const url = process.env.DATABASE_URL;
  if (!url) {
    const err = new Error("Server is missing DATABASE_URL (Neon Postgres connection string).");
    err.code = "MISSING_DATABASE_URL";
    throw err;
  }
  return neon(url);
}

let schemaPromise = null;

export async function ensureSchema(sql) {
  if (schemaPromise) return schemaPromise;
  schemaPromise = (async () => {
    await sql`
      CREATE TABLE IF NOT EXISTS customers (
        id SERIAL PRIMARY KEY,
        name TEXT NOT NULL,
        name_norm TEXT NOT NULL UNIQUE,
        mobile TEXT,
        email TEXT,
        created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
        updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
      )
    `;
    await sql`
      CREATE TABLE IF NOT EXISTS customer_purchases (
        id SERIAL PRIMARY KEY,
        customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
        product_name TEXT NOT NULL,
        product_name_norm TEXT NOT NULL,
        uom TEXT,
        last_rate NUMERIC(12, 2),
        last_bill_date DATE,
        gst_percent NUMERIC(5, 2),
        last_purchased_at TIMESTAMPTZ NOT NULL DEFAULT now(),
        UNIQUE (customer_id, product_name_norm)
      )
    `;
    await sql`
      ALTER TABLE customer_purchases
      ADD COLUMN IF NOT EXISTS last_bill_date DATE
    `;
    await sql`
      CREATE INDEX IF NOT EXISTS idx_customer_purchases_customer_id
      ON customer_purchases (customer_id)
    `;
  })().catch((err) => {
    schemaPromise = null;
    throw err;
  });
  return schemaPromise;
}

export function handleDbError(res, err) {
  const status = err?.code === "MISSING_DATABASE_URL" ? 500 : 502;
  return res.status(status).json({ error: err?.message || "Database error." });
}
