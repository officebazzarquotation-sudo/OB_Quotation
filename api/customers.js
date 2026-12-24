// Vercel Serverless Function: /api/customers
// Lists saved customers (with purchase counts), fetches one customer's product history,
// or deletes a customer record.

import { getSql, ensureSchema, handleDbError } from "./_lib/db.js";

export default async function handler(req, res) {
  let sql;
  try {
    sql = getSql();
    await ensureSchema(sql);
  } catch (err) {
    return handleDbError(res, err);
  }

  try {
    if (req.method === "GET") {
      const idParam = req.query?.id;
      if (idParam !== undefined && idParam !== "") {
        const customerId = Number(idParam);
        if (!Number.isInteger(customerId) || customerId <= 0) {
          return res.status(400).json({ error: "Invalid customer id." });
        }
        const [customer] = await sql`
          SELECT id, name, mobile, email, created_at, updated_at
          FROM customers
          WHERE id = ${customerId}
          LIMIT 1
        `;
        if (!customer) {
          return res.status(404).json({ error: "Customer not found." });
        }
        const products = await sql`
          SELECT id, product_name, uom, last_rate, gst_percent, last_purchased_at
          FROM customer_purchases
          WHERE customer_id = ${customerId}
          ORDER BY product_name ASC
        `;
        return res.status(200).json({ customer, products });
      }

      const customers = await sql`
        SELECT
          c.id,
          c.name,
          c.mobile,
          c.email,
          c.updated_at,
          COUNT(p.id)::int AS product_count
        FROM customers c
        LEFT JOIN customer_purchases p ON p.customer_id = c.id
        GROUP BY c.id
        ORDER BY lower(c.name) ASC
      `;
      return res.status(200).json({ customers });
    }

    if (req.method === "DELETE") {
      const customerId = Number(req.query?.id);
      if (!Number.isInteger(customerId) || customerId <= 0) {
        return res.status(400).json({ error: "Invalid customer id." });
      }
      const deleted = await sql`
        DELETE FROM customers
        WHERE id = ${customerId}
        RETURNING id
      `;
      if (deleted.length === 0) {
        return res.status(404).json({ error: "Customer not found." });
      }
      return res.status(200).json({ deletedId: customerId });
    }

    res.setHeader("Allow", "GET, DELETE");
    return res.status(405).json({ error: "Method not allowed." });
  } catch (err) {
    return handleDbError(res, err);
  }
}
