// Vercel Serverless Function: /api/extract-pdf
// Keeps GEMINI_API_KEY on the server and handles both:
//   - kind: "pages"  -> PDF/photo page images (base64 JPEG)
//   - kind: "sheet"  -> messy spreadsheet rows as plain text

const PDF_EXTRACT_PROMPT = `These images are pages from a supplier item request or invoice/bill — could be a printed/typed table, a photographed handwritten note, a filled paper form, or a tax invoice/sales bill with a priced item table. Extract every line item.

Output ONLY compact JSON, no prose, no markdown fences, in exactly this shape:
{"bill_to":{"company":"","address":"","name":"","mobile":"","email":""},"items":[["<item description>",<qty or null>,"<unit or empty string>",<rate or null>,<gst percent or null>], ...]}

Rules:
- "bill_to" is the CUSTOMER / BUYER the document is addressed or billed to — look for "Bill To", "Billed To", "Billing Address", "Buyer", "Customer", "To:" (use "Ship To"/"Consignee" only if no billing party is shown). It is NOT the seller who issued the document (the letterhead / "From" / company whose name is at the top with its own GSTIN and bank details). company = the buyer's business name; address = the buyer's address as up to 3 lines joined with "\\n" (street, area, city + pincode; add "GSTIN: …" as the last line only if there is room within 3 lines); name = a contact person if one is named; mobile = a phone number; email = an email address. Use "" for any part that isn't shown. If this page shows no buyer details at all, set "bill_to" to null. Never invent details.
- Merge multi-line details (name, size, material, spec, brand) for one item into a single description string.
- If a quantity is missing or truly unreadable, use null.
- If a unit isn't stated, infer a short common one from context (Nos, Ltr, Kg, Box, Pkt, Bundle); use "" only if you can't infer anything.
- The 4th field is the item's per-unit price — look for a column labeled Rate, Price, Unit Price, or similar (NOT the line's total/Amount column, which is qty × rate). Use null if no per-unit rate is given.
- The 5th field is the item's GST/tax percentage for that line, as a plain number (e.g. 18, 12, 5, 0) — read it from the line's own "GST %" / "Tax %" / "IGST %" column. If only separate CGST and SGST percentages are shown for the line, add them together (9 + 9 = 18). A genuine 0% is 0, not null. Use null only if the line gives no GST/tax percentage at all. Do NOT take it from the summary/slab table at the bottom of the page.
- For handwriting, make your best reasonable interpretation using common stationery/housekeeping/office-supply trade terms.
- Skip headers, titles, letterhead text, subtotal/tax/grand-total rows, and anything that isn't a requested/billed item.
- Compact JSON only — no explanation.`;

function buildSheetSplitPrompt(headerRow) {
  return `The rows below are from a spreadsheet of requested items. The item description, quantity, and unit could not be reliably separated into columns automatically — they may be combined in one cell (e.g. "10 kg widgets"), spread unevenly across several columns, or otherwise messy. Row ${headerRow} is the header row.

For every row that represents a real requested item (skip the header, blank rows, section titles, and totals), extract:
- the item description (merge relevant details for that item — name, size, spec, brand — into one string)
- the quantity (a plain number, or null if truly unreadable or missing)
- the unit (a short unit like Nos, Kg, Ltr, Box, Pkt, Bundle; infer one from context if it isn't stated, use "" only if nothing can be inferred)
- the per-unit rate/price, if any cell gives one (look for something like Rate, Price, Unit Price — NOT a line total/Amount that's qty × rate); null if none is given
- the GST/tax percentage for that row as a plain number (e.g. 18, 5, 0), if a cell gives one; null if none is given

Each row below is given as "<row index>: <cell> | <cell> | ...", with row indices matching the ones given here.

Output ONLY compact JSON, no prose, no markdown fences, in exactly this shape:
[[<row index from below>,"<item description>",<qty or null>,"<unit or empty string>",<rate or null>,<gst percent or null>], ...]

Rows:
`;
}

export const config = {
  maxDuration: 60,
};

export default async function handler(req, res) {
  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");
    return res.status(405).json({ error: "Method not allowed. Use POST." });
  }

  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    return res.status(500).json({ error: "Server is missing GEMINI_API_KEY configuration." });
  }

  const body = typeof req.body === "string" ? safeJsonParse(req.body) : req.body;
  if (!body || typeof body !== "object") {
    return res.status(400).json({ error: "Invalid JSON request body." });
  }

  let parts;
  if (body.kind === "pages") {
    const images = Array.isArray(body.images) ? body.images.filter((s) => typeof s === "string" && s.length > 0) : [];
    if (images.length === 0) {
      return res.status(400).json({ error: "No page images provided." });
    }
    parts = [
      { text: PDF_EXTRACT_PROMPT },
      ...images.map((data) => ({
        inline_data: {
          mime_type: "image/jpeg",
          data,
        },
      })),
    ];
  } else if (body.kind === "sheet") {
    const table = typeof body.table === "string" ? body.table : "";
    if (!table.trim()) {
      return res.status(400).json({ error: "No sheet rows provided." });
    }
    const headerRow = Number.isInteger(body.headerRow) ? body.headerRow : 0;
    parts = [{ text: buildSheetSplitPrompt(headerRow) + table }];
  } else {
    return res.status(400).json({ error: "Invalid request kind. Expected 'pages' or 'sheet'." });
  }

  const model = process.env.GEMINI_MODEL || "gemini-3.5-flash-lite";
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;

  try {
    const upstream = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ role: "user", parts }],
        generationConfig: {
          temperature: 0,
          responseMimeType: "application/json",
          maxOutputTokens: 8192,
        },
      }),
    });

    const data = await upstream.json().catch(() => null);
    if (!upstream.ok) {
      const message = data?.error?.message || `Gemini API error (status ${upstream.status}).`;
      const status = upstream.status === 429 ? 429 : upstream.status >= 500 ? 502 : upstream.status;
      return res.status(status).json({ error: message });
    }

    const candidate = data?.candidates?.[0];
    if (!candidate) {
      const blockReason = data?.promptFeedback?.blockReason;
      return res.status(422).json({
        error: blockReason
          ? `The model could not process this file (${blockReason}).`
          : "The model returned no content.",
      });
    }

    const text = (candidate.content?.parts || [])
      .map((p) => (typeof p.text === "string" ? p.text : ""))
      .join("");
    const truncated = candidate.finishReason === "MAX_TOKENS";

    return res.status(200).json({ text, truncated });
  } catch (err) {
    return res.status(502).json({ error: err?.message || "Failed to contact Gemini API." });
  }
}

function safeJsonParse(str) {
  try {
    return JSON.parse(str);
  } catch {
    return null;
  }
}
