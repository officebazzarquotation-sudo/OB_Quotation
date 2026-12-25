// Vercel Serverless Function: /api/match-products
// Looks up a customer in Neon Postgres. If the customer has previous purchases,
// uses Gemini (GEMINI_API_KEY_2) to match uploaded item names against the customer's
// canonical previous product names. Never invents names: Gemini returns an index
// into the database's exact product list, and the server maps it back.

import { getSql, ensureSchema, normKey, normPhone, readBody, handleDbError } from "./_lib/db.js";
import { fetchGeminiWithRetry } from "./_lib/gemini.js";

export const config = {
  maxDuration: 60,
};

const MATCH_BATCH_SIZE = 60;
const LARGE_HISTORY_THRESHOLD = 200;
const MAX_CANDIDATES_PER_BATCH = 180;
const CANDIDATES_PER_ITEM = 18;

const CAND_STOP_WORDS = new Set(["the", "and", "for", "with", "pack", "pcs", "nos", "ltr", "ml", "gm", "gsm", "box", "pkt", "set", "of", "in", "to"]);

function tokenizeForScore(str) {
  return String(str ?? "")
    .toLowerCase()
    // Split letter/digit boundaries so "75gsm" matches "75 gsm" and "a4" stays intact cleanly
    .replace(/([a-z])(\d)/g, "$1 $2")
    .replace(/(\d)([a-z])/g, "$1 $2")
    .replace(/[^a-z0-9]+/g, " ")
    .split(" ")
    .filter((t) => t && !CAND_STOP_WORDS.has(t));
}

function makeBigrams(str) {
  const s = normKey(str).replace(/\s+/g, "");
  const out = new Set();
  for (let i = 0; i < s.length - 1; i++) out.add(s.slice(i, i + 2));
  return out;
}

function scoreCandidate(queryTokens, queryBigrams, candTokens, candTokenSet, candBigrams) {
  let score = 0;
  for (const qt of queryTokens) {
    const isNum = /^\d+$/.test(qt);
    if (candTokenSet.has(qt)) {
      score += isNum ? 2.5 : Math.min(4, 1.5 + qt.length * 0.4);
      continue;
    }
    if (qt.length >= 3) {
      if (candTokens.some((ct) => ct.startsWith(qt) || (ct.length >= 3 && qt.startsWith(ct)))) {
        score += 1.8;
      }
    }
  }
  if (queryBigrams.size > 0 && candBigrams.size > 0) {
    let overlap = 0;
    for (const bg of queryBigrams) {
      if (candBigrams.has(bg)) overlap++;
    }
    score += (overlap / Math.max(queryBigrams.size, candBigrams.size)) * 3.5;
  }
  return score;
}

// For customers with >200 saved items, narrow the DB list per uploaded batch so Gemini
// stays fast, accurate, and well inside token/rate limits. Returns global indices into
// previousItems so Gemini still only picks from the customer's real saved product names.
function selectCandidateIndices(uploadedBatch, previousItems) {
  if (previousItems.length <= LARGE_HISTORY_THRESHOLD) {
    return previousItems.map((_, idx) => idx);
  }

  const candMeta = previousItems.map((item, idx) => {
    const tokens = tokenizeForScore(item.name);
    return { idx, tokens, tokenSet: new Set(tokens), bigrams: makeBigrams(item.name) };
  });

  const bestScoreByIdx = new Map();
  for (const u of uploadedBatch) {
    const qTokens = tokenizeForScore(u.material);
    const qBigrams = makeBigrams(u.material);
    const scored = [];
    for (const cm of candMeta) {
      const s = scoreCandidate(qTokens, qBigrams, cm.tokens, cm.tokenSet, cm.bigrams);
      if (s > 0.6) scored.push({ idx: cm.idx, s });
    }
    scored.sort((a, b) => b.s - a.s);
    const top = scored.slice(0, CANDIDATES_PER_ITEM);
    for (const t of top) {
      const prev = bestScoreByIdx.get(t.idx) ?? 0;
      if (t.s > prev) bestScoreByIdx.set(t.idx, t.s);
    }
  }

  const chosen = [...bestScoreByIdx.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, MAX_CANDIDATES_PER_BATCH)
    .map(([idx]) => idx)
    .sort((a, b) => a - b);

  return chosen;
}

function toRateNumber(val) {
  if (val === null || val === undefined || val === "") return null;
  const n = Number(val);
  return Number.isFinite(n) ? n : null;
}

function buildMatchPrompt(uploadedBatch, previousNames) {
  const prevLines = previousNames.map((name, i) => `${i}: ${name}`).join("\n");
  const upLines = uploadedBatch.map((u) => `${u.index}: ${u.material}`).join("\n");

  return `You are matching items from a customer's new order/quotation against that same customer's previous purchase history.

For each uploaded item below, decide if it refers to the EXACT same product in the previous purchase list (even if written shorter, reordered, abbreviated, with minor typos, or missing words like "Pen", "Packet", "Bottle", size suffix format, etc.).

Example of a VALID match:
- Uploaded: "Rorito Blue"  |  Previous: "Rorito Blue Pen"  -> MATCH (same brand & color/product)
- Uploaded: "A4 Paper 75gsm" | Previous: "JK Copier A4 75 GSM Paper" -> MATCH only if there is no ambiguity

Strict rules to avoid WRONG matches:
- Do NOT match if the color, flavor, size, capacity, GSM, model, or brand clearly differs (e.g. "Blue Pen" != "Black Pen", "A4 Paper" != "A3 Paper", "500ml" != "1 Ltr").
- Do NOT match if two different previous items are equally plausible and you can't tell which one is meant.
- If there is NO clear match, use null. Never guess.

Previous purchases (<prevIndex>: <product name>):
${prevLines}

Uploaded items (<itemIndex>: <product name>):
${upLines}

Output ONLY compact JSON, no prose, no markdown fences, in exactly this shape:
[[<itemIndex>, <prevIndex or null>], ...]`;
}

async function callGeminiMatch(apiKey, model, uploadedBatch, candidateNames) {
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const prompt = buildMatchPrompt(uploadedBatch, candidateNames);

  const { data } = await fetchGeminiWithRetry(endpoint, {
    contents: [{ role: "user", parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0,
      responseMimeType: "application/json",
      maxOutputTokens: 4096,
    },
  });

  const candidate = data?.candidates?.[0];
  if (!candidate) return [];
  const text = (candidate.content?.parts || [])
    .map((p) => (typeof p.text === "string" ? p.text : ""))
    .join("")
    .replace(/```json|```/g, "")
    .trim();

  let pairs;
  try {
    pairs = JSON.parse(text);
  } catch {
    const err = new Error("Couldn't parse AI matching response as JSON.");
    err.status = 502;
    throw err;
  }
  return Array.isArray(pairs) ? pairs : [];
}

async function findCustomer(sql, { customerId, customerName, mobile, email }) {
  if (Number.isInteger(Number(customerId)) && Number(customerId) > 0) {
    const [byId] = await sql`
      SELECT id, name, mobile, email FROM customers WHERE id = ${Number(customerId)} LIMIT 1
    `;
    if (byId) return byId;
  }

  const nameNorm = normKey(customerName);
  if (nameNorm) {
    const [byName] = await sql`
      SELECT id, name, mobile, email FROM customers WHERE name_norm = ${nameNorm} LIMIT 1
    `;
    if (byName) return byName;
  }

  const emailClean = String(email ?? "").trim().toLowerCase();
  if (emailClean) {
    const [byEmail] = await sql`
      SELECT id, name, mobile, email FROM customers WHERE lower(email) = ${emailClean} LIMIT 1
    `;
    if (byEmail) return byEmail;
  }

  const phoneDigits = normPhone(mobile);
  if (phoneDigits) {
    const candidates = await sql`
      SELECT id, name, mobile, email FROM customers WHERE mobile IS NOT NULL AND mobile <> ''
    `;
    const byPhone = candidates.find((c) => normPhone(c.mobile) === phoneDigits);
    if (byPhone) return byPhone;
  }

  return null;
}

export default async function handler(req, res) {
  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");
    return res.status(405).json({ error: "Method not allowed. Use POST." });
  }

  const body = readBody(req);
  if (!body || typeof body !== "object") {
    return res.status(400).json({ error: "Invalid JSON request body." });
  }

  const rawItems = Array.isArray(body.items) ? body.items : [];
  const uploaded = rawItems
    .map((it, index) => ({
      index,
      material: String(typeof it === "string" ? it : it?.material ?? "").trim(),
    }))
    .filter((u) => u.material !== "");

  if (uploaded.length === 0) {
    return res.status(200).json({ found: false, customer: null, matches: [] });
  }

  let sql;
  try {
    sql = getSql();
    await ensureSchema(sql);
  } catch (err) {
    return handleDbError(res, err);
  }

  let customer;
  let previousItems = [];
  let previousNames = [];
  try {
    customer = await findCustomer(sql, {
      customerId: body.customerId,
      customerName: body.customerName,
      mobile: body.mobile,
      email: body.email,
    });
    if (!customer) {
      return res.status(200).json({ found: false, customer: null, matches: [] });
    }

    const rows = await sql`
      SELECT product_name, last_rate
      FROM customer_purchases
      WHERE customer_id = ${customer.id}
      ORDER BY product_name ASC
    `;
    previousItems = rows.map((r) => ({ name: r.product_name, rate: toRateNumber(r.last_rate) }));
    previousNames = previousItems.map((p) => p.name);
    if (previousItems.length === 0) {
      return res.status(200).json({
        found: true,
        customer: { id: customer.id, name: customer.name, mobile: customer.mobile, email: customer.email, productCount: 0 },
        matches: [],
      });
    }
  } catch (err) {
    return handleDbError(res, err);
  }

  // Exact (case/spacing-insensitive) matches resolve immediately without asking AI.
  // Return them even when the name is already identical if we have a saved rate to apply.
  const exactMap = new Map(previousItems.map((item) => [normKey(item.name), item]));
  const matches = [];
  const needAi = [];

  for (const u of uploaded) {
    const exact = exactMap.get(normKey(u.material));
    if (exact) {
      if (exact.name !== u.material || exact.rate !== null) {
        matches.push({ index: u.index, original: u.material, matched: exact.name, rate: exact.rate, method: "exact" });
      }
    } else {
      needAi.push(u);
    }
  }

  if (needAi.length > 0) {
    const apiKey = process.env.GEMINI_API_KEY_2;
    if (!apiKey) {
      return res.status(500).json({ error: "Server is missing GEMINI_API_KEY_2 configuration." });
    }
    const model = process.env.GEMINI_MATCH_MODEL || process.env.GEMINI_MODEL || "gemini-3.5-flash-lite";
    const originalByIndex = new Map(needAi.map((u) => [u.index, u.material]));

    try {
      for (let i = 0; i < needAi.length; i += MATCH_BATCH_SIZE) {
        const batch = needAi.slice(i, i + MATCH_BATCH_SIZE);
        const candidateGlobalIndices = selectCandidateIndices(batch, previousItems);
        if (candidateGlobalIndices.length === 0) continue;
        const candidateNames = candidateGlobalIndices.map((gIdx) => previousNames[gIdx]);
        const pairs = await callGeminiMatch(apiKey, model, batch, candidateNames);
        for (const pair of pairs) {
          if (!Array.isArray(pair) || pair.length < 2) continue;
          const itemIdx = Number(pair[0]);
          const localPrevIdx = pair[1] === null || pair[1] === undefined || pair[1] === "" ? NaN : Number(pair[1]);
          if (!Number.isInteger(itemIdx) || !originalByIndex.has(itemIdx)) continue;
          if (!Number.isInteger(localPrevIdx) || localPrevIdx < 0 || localPrevIdx >= candidateGlobalIndices.length) continue;

          const prevItem = previousItems[candidateGlobalIndices[localPrevIdx]];
          const original = originalByIndex.get(itemIdx);
          if (prevItem?.name && (prevItem.name !== original || prevItem.rate !== null)) {
            matches.push({ index: itemIdx, original, matched: prevItem.name, rate: prevItem.rate, method: "ai" });
          }
        }
      }
    } catch (err) {
      return res.status(err?.status || 502).json({ error: err?.message || "Failed to match products with AI." });
    }
  }

  return res.status(200).json({
    found: true,
    customer: {
      id: customer.id,
      name: customer.name,
      mobile: customer.mobile,
      email: customer.email,
      productCount: previousNames.length,
    },
    matches,
  });
}
