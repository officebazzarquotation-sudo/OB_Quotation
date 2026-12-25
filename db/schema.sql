-- Neon Postgres schema for OfficeBazzar Quotation Builder
-- Stores previous customer purchase history so uploaded items can be
-- standardized to the customer's previously purchased product names.
-- Safe to run multiple times (idempotent).

CREATE TABLE IF NOT EXISTS customers (
  id SERIAL PRIMARY KEY,
  name TEXT NOT NULL,
  name_norm TEXT NOT NULL UNIQUE,
  mobile TEXT,
  email TEXT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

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
);

CREATE INDEX IF NOT EXISTS idx_customer_purchases_customer_id
  ON customer_purchases (customer_id);

CREATE INDEX IF NOT EXISTS idx_customers_mobile
  ON customers (mobile)
  WHERE mobile IS NOT NULL AND mobile <> '';

CREATE INDEX IF NOT EXISTS idx_customers_email_lower
  ON customers (lower(email))
  WHERE email IS NOT NULL AND email <> '';
