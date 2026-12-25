// Vercel Serverless Function: /api/import-purchases
// Bulk upserts customer previous-purchase rows into Neon Postgres.
// Request body: { rows: [{ customer, product, uom?, rate?, gst?, mobile?, email? }] }

import { getSql, ensureSchema, normKey, readBody, handleDbError } from "./_lib/db.js";

export const config = {
  maxDuration: 60,
};

const MAX_ROWS_PER_IMPORT = 10000;

function parseIsoDate(raw) {
  if (raw === null || raw === undefined || raw === "") return null;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    // Excel serial date (typical modern range ~1982–2119)
    if (raw > 30000 && raw < 80000) {
      const dt = new Date(Date.UTC(1899, 11, 30) + raw * 86400000);
      if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
    }
    return null;
  }
  const s = String(raw).trim();
  if (!s) return null;
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    const dt = new Date(Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])));
    if (!Number.isNaN(dt.getTime()) && dt.getUTCMonth() === Number(iso[2]) - 1) {
      return `${iso[1]}-${iso[2]}-${iso[3]}`;
    }
    return null;
  }
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (dmy) {
    const y = dmy[3].length === 2 ? 2000 + Number(dmy[3]) : Number(dmy[3]);
    const m = Number(dmy[2]);
    const d = Number(dmy[1]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const dt = new Date(Date.UTC(y, m - 1, d));
      if (!Number.isNaN(dt.getTime()) && dt.getUTCMonth() === m - 1) {
        return dt.toISOString().slice(0, 10);
      }
    }
    return null;
  }
  const ts = Date.parse(s);
  if (Number.isNaN(ts)) return null;
  return new Date(ts).toISOString().slice(0, 10);
}

export default async function handler(req, res) {
  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");
    return res.status(405).json({ error: "Method not allowed. Use POST." });
  }

  const body = readBody(req);
  const rawRows = Array.isArray(body?.rows) ? body.rows : null;
  if (!rawRows || rawRows.length === 0) {
    return res.status(400).json({ error: "No purchase rows provided." });
  }
  if (rawRows.length > MAX_ROWS_PER_IMPORT) {
    return res.status(400).json({ error: `Too many rows (max ${MAX_ROWS_PER_IMPORT} per upload).` });
  }

  // Deduplicate customers and (customer, product) pairs in memory before writing.
  const customerMap = new Map(); // name_norm -> { name, mobile, email }
  const purchaseMap = new Map(); // `${name_norm}|${product_norm}` -> row
  let skipped = 0;

  for (const r of rawRows) {
    const customer = String(r?.customer ?? "").trim();
    const product = String(r?.product ?? "").trim();
    const custNorm = normKey(customer);
    const prodNorm = normKey(product);
    if (!custNorm || !prodNorm) {
      skipped++;
      continue;
    }

    const mobile = String(r?.mobile ?? "").trim();
    const email = String(r?.email ?? "").trim();
    const existingCust = customerMap.get(custNorm);
    if (!existingCust) {
      customerMap.set(custNorm, { name: customer, mobile: mobile || null, email: email || null });
    } else {
      if (!existingCust.mobile && mobile) existingCust.mobile = mobile;
      if (!existingCust.email && email) existingCust.email = email;
    }

    const uom = String(r?.uom ?? "").trim() || null;
    const rateNum = r?.rate === "" || r?.rate === null || r?.rate === undefined ? null : Number(r.rate);
    const rate = rateNum !== null && Number.isFinite(rateNum) ? Math.round(rateNum * 100) / 100 : null;
    const gstNum = r?.gst === "" || r?.gst === null || r?.gst === undefined ? null : Number(r.gst);
    const gst = gstNum !== null && Number.isFinite(gstNum) ? Math.round(gstNum * 100) / 100 : null;
    const billDate = parseIsoDate(r?.billDate);

    const key = `${custNorm}|${prodNorm}`;
    const prev = purchaseMap.get(key);
    const incomingNewerOrEqual =
      !prev ||
      (billDate && !prev.billDate) ||
      (billDate && prev.billDate && billDate >= prev.billDate) ||
      (!billDate && !prev.billDate);

    if (incomingNewerOrEqual) {
      purchaseMap.set(key, {
        custNorm,
        product,
        prodNorm,
        uom: uom || prev?.uom || null,
        rate: rate !== null ? rate : (prev?.rate ?? null),
        gst: gst !== null ? gst : (prev?.gst ?? null),
        billDate: billDate || prev?.billDate || null,
      });
    } else if (prev) {
      // Older row in the same batch: only backfill fields the newer row left empty.
      purchaseMap.set(key, {
        ...prev,
        uom: prev.uom || uom || null,
        rate: prev.rate !== null ? prev.rate : rate,
        gst: prev.gst !== null ? prev.gst : gst,
      });
    }
  }

  if (purchaseMap.size === 0) {
    return res.status(400).json({ error: "No valid rows found — each row needs both a Customer and a Product name." });
  }

  let sql;
  try {
    sql = getSql();
    await ensureSchema(sql);
  } catch (err) {
    return handleDbError(res, err);
  }

  try {
    // Upsert customers in parallel chunks and collect their DB ids.
    const customerIdByNorm = new Map();
    const customerEntries = [...customerMap.entries()];
    const CUST_CHUNK = 15;
    for (let i = 0; i < customerEntries.length; i += CUST_CHUNK) {
      const slice = customerEntries.slice(i, i + CUST_CHUNK);
      await Promise.all(
        slice.map(async ([custNorm, c]) => {
          const [row] = await sql`
            INSERT INTO customers (name, name_norm, mobile, email)
            VALUES (${c.name}, ${custNorm}, ${c.mobile}, ${c.email})
            ON CONFLICT (name_norm) DO UPDATE SET
              mobile = COALESCE(NULLIF(EXCLUDED.mobile, ''), customers.mobile),
              email = COALESCE(NULLIF(EXCLUDED.email, ''), customers.email),
              updated_at = now()
            RETURNING id
          `;
          customerIdByNorm.set(custNorm, row.id);
        })
      );
    }

    // Batch upsert customer_purchases in chunks using parallel parameterized queries.
    const purchases = [...purchaseMap.values()];
    const CHUNK = 50;
    for (let i = 0; i < purchases.length; i += CHUNK) {
      const slice = purchases.slice(i, i + CHUNK);
      await Promise.all(
        slice.map((p) => {
          const customerId = customerIdByNorm.get(p.custNorm);
          return sql`
            INSERT INTO customer_purchases (
              customer_id, product_name, product_name_norm, uom, last_rate, last_bill_date, gst_percent, last_purchased_at
            )
            VALUES (
              ${customerId}, ${p.product}, ${p.prodNorm}, ${p.uom}, ${p.rate}, ${p.billDate}::date, ${p.gst}, now()
            )
            ON CONFLICT (customer_id, product_name_norm) DO UPDATE SET
              product_name = CASE
                WHEN EXCLUDED.last_bill_date IS NOT NULL
                  AND customer_purchases.last_bill_date IS NOT NULL
                  AND EXCLUDED.last_bill_date < customer_purchases.last_bill_date
                THEN customer_purchases.product_name
                ELSE EXCLUDED.product_name
              END,
              uom = COALESCE(NULLIF(EXCLUDED.uom, ''), customer_purchases.uom),
              last_rate = CASE
                WHEN EXCLUDED.last_rate IS NULL THEN customer_purchases.last_rate
                WHEN customer_purchases.last_rate IS NULL THEN EXCLUDED.last_rate
                WHEN EXCLUDED.last_bill_date IS NULL AND customer_purchases.last_bill_date IS NOT NULL THEN customer_purchases.last_rate
                WHEN customer_purchases.last_bill_date IS NULL THEN EXCLUDED.last_rate
                WHEN EXCLUDED.last_bill_date >= customer_purchases.last_bill_date THEN EXCLUDED.last_rate
                ELSE customer_purchases.last_rate
              END,
              last_bill_date = CASE
                WHEN EXCLUDED.last_bill_date IS NULL THEN customer_purchases.last_bill_date
                WHEN customer_purchases.last_bill_date IS NULL THEN EXCLUDED.last_bill_date
                WHEN EXCLUDED.last_bill_date >= customer_purchases.last_bill_date THEN EXCLUDED.last_bill_date
                ELSE customer_purchases.last_bill_date
              END,
              gst_percent = COALESCE(EXCLUDED.gst_percent, customer_purchases.gst_percent),
              last_purchased_at = CASE
                WHEN EXCLUDED.last_bill_date IS NOT NULL
                  AND customer_purchases.last_bill_date IS NOT NULL
                  AND EXCLUDED.last_bill_date < customer_purchases.last_bill_date
                THEN customer_purchases.last_purchased_at
                ELSE now()
              END
          `;
        })
      );
    }

    return res.status(200).json({
      customersUpserted: customerMap.size,
      productsUpserted: purchases.length,
      skipped,
    });
  } catch (err) {
    return handleDbError(res, err);
  }
}
