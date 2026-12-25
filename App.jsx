import React, { useState, useRef, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Upload,
  FileSpreadsheet,
  FileText,
  AlertTriangle,
  Check,
  Trash2,
  Plus,
  ArrowRight,
  ArrowLeft,
  Download,
  RotateCcw,
  Sparkles,
  History,
  Undo2,
  X,
  Search,
  ChevronDown,
} from "lucide-react";

// ---------- palette / tokens ----------
const C = {
  ink: "#1F3A5F",
  inkDark: "#152A45",
  paper: "#F6F3EA",
  paperDark: "#EDE7D6",
  card: "#FFFFFF",
  gold: "#A9741F",
  goldSoft: "#F1E4C6",
  text: "#2B2A28",
  muted: "#6F6C63",
  border: "#DCD5C0",
  danger: "#B23A34",
  dangerSoft: "#F6E2E0",
  good: "#3E6B4F",
  goodSoft: "#E1EBE3",
};

const SERIF = '"Iowan Old Style", "Palatino Linotype", Georgia, "Times New Roman", serif';

// The original quotation template file, embedded as-is (base64). We never rebuild the
// sheet from scratch — we load these exact bytes, edit specific cell values in place,
// and clone rows using the template's own styles when more rows are needed. This is
// what keeps every color, border, font and number format identical to the original.
const TEMPLATE_B64 =
  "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";

// ---------- column detection on the SOURCE file being imported ----------
const KEYWORDS = {
  slno: ["s.no", "s no", "sno", "sl.no", "sl no", "slno", "s.n", "serial no", "serial number", "sr.no", "sr no"],
  material: [
    "item", "items", "material", "materials", "product", "products",
    "particulars", "particular", "name of item", "item name",
    "goods", "product name", "item name",
  ],
  qty: ["qty", "quantity", "q.ty", "qty."],
  uom: ["uom", "unit", "units", "u.o.m", "measure", "measurement"],
  brand: ["brand", "recommended brand", "preferred brand", "make", "manufacturer"],
  remarks: ["remark", "remarks", "note", "notes", "specification", "spec", "purpose", "usage", "location", "description"],
  rate: ["rate", "price", "cost", "amount", "value", "mrp"],
  gst: ["gst", "gst%", "gst %", "tax", "tax%", "vat", "gst rate", "tax rate"],
};

// Generic short keywords (like "unit" or "make") are real header words on their own,
// but as a raw substring they also false-positive inside unrelated multi-word headers
// (e.g. "unit" inside "Unit Price"). If a header contains one of these "disqualifier"
// words, we skip matching it to the paired category even if a keyword also appears —
// the disqualifier wins because it signals the column means something else entirely.
const DISQUALIFIERS = {
  uom: ["price", "rate", "cost", "amount", "value", "mrp", "total"],
  // "Product Type", "Product Group Code" etc. contain the word "product" but are not
  // the item-name column — without this, autoMap grabs the first "product"-containing
  // header it sees, which can be one of these instead of the real "Product Name" column.
  material: ["type", "group"],
  // "GST Rate" / "Tax Rate" contain "rate" but mean tax percentage, not unit price.
  rate: ["gst", "tax", "vat"],
};

function norm(s) {
  // Non-alphanumeric separators (/, -, (), etc.) become spaces rather than being
  // deleted, so "Make/Manufacturer" stays two boundary-separated words instead of
  // collapsing into "makemanufacturer" — which would defeat whole-word matching.
  return String(s ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9. ]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

// Whole-word/phrase match instead of raw substring, so "make" matches a header that
// says "Make" or "Make/Brand" but not one that happens to contain "make" mid-word
// (e.g. "Remake", "Handmade").
function hasWord(t, keyword) {
  const k = norm(keyword);
  if (!k) return false;
  if (t === k) return true;
  const esc = k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  // boundary = start/end of string OR any non-alphanumeric char (space, period, slash…)
  // so "SL NO." still matches keyword "sl no", but "Unit Price" only matches "unit"
  // as its own word, not as a fragment glued to unrelated letters.
  return new RegExp(`(?:^|[^a-z0-9])${esc}(?:$|[^a-z0-9])`).test(t);
}

function matchCategory(cellValue) {
  const t = norm(cellValue);
  if (!t) return null;
  const order = ["slno", "qty", "uom", "gst", "rate", "brand", "material", "remarks"];
  for (const cat of order) {
    const disq = DISQUALIFIERS[cat];
    if (disq && disq.some((d) => hasWord(t, d))) continue;
    if (KEYWORDS[cat].some((k) => hasWord(t, k))) return cat;
  }
  return null;
}

function excelColLetter(idx) {
  let s = "";
  let n = idx + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function detectHeaderRow(aoa) {
  let best = { row: 0, score: 0 };
  const limit = Math.min(20, aoa.length);
  for (let r = 0; r < limit; r++) {
    const row = aoa[r] || [];
    const cats = new Set();
    row.forEach((cell) => {
      const c = matchCategory(cell);
      if (c) cats.add(c);
    });
    if (cats.size > best.score) best = { row: r, score: cats.size };
  }
  return best.score >= 2 ? best.row : 0;
}

function buildColumns(aoa, headerRow) {
  const sample = aoa.slice(0, Math.min(aoa.length, 30));
  const width = Math.max(1, ...sample.map((r) => (r ? r.length : 0)));
  const headerCells = aoa[headerRow] || [];
  const cols = [];
  for (let i = 0; i < width; i++) {
    const raw = headerCells[i];
    const label = raw !== undefined && raw !== "" ? String(raw).trim() : "";
    cols.push({ idx: i, letter: excelColLetter(i), label: label || `(Column ${excelColLetter(i)})` });
  }
  return cols;
}

function autoMap(aoa, headerRow) {
  const map = { slno: null, material: null, qty: null, uom: null, remarks: null, brand: null, rate: null, gst: null };
  const headerCells = aoa[headerRow] || [];
  headerCells.forEach((cell, i) => {
    const cat = matchCategory(cell);
    if (cat && map[cat] == null) map[cat] = i;
  });
  return map;
}

function detectCombined(aoa, headerRow, map) {
  if (map.uom != null || map.qty == null) return false;
  let letters = 0;
  let total = 0;
  for (let r = headerRow + 1; r < Math.min(aoa.length, headerRow + 8); r++) {
    const v = aoa[r] ? aoa[r][map.qty] : undefined;
    if (v === undefined || v === "") continue;
    total++;
    if (typeof v === "string" && /[a-zA-Z]/.test(v)) letters++;
  }
  return total > 0 && letters / total >= 0.5;
}

// Some source files put the unit right in the item name instead of a separate
// column, e.g. "Empty spray bottle-1 L". When the Uom field is otherwise blank,
// pull a trailing "-<number><unit>" off the name and use it as the Uom.
const EMBEDDED_UOM_RE =
  /-\s*(?:\d+(?:\.\d+)?)\s*(l|litre|litres|ltr|ml|kg|kgs|gm|gms|g|mg|cm|mm|m|pcs|pc|box|pack|packet|set|inch|ft|oz|lb|nos)\.?\s*$/i;

function extractEmbeddedUom(material) {
  const m = material.match(EMBEDDED_UOM_RE);
  if (!m) return null;
  const uom = m[1].trim();
  const name = material.slice(0, m.index).trim();
  if (!name) return null;
  return { name, uom };
}

function parseQtyUom(raw) {
  if (raw === "" || raw === undefined || raw === null) return { qty: "", uom: "", flagged: false };
  if (typeof raw === "number") return { qty: raw, uom: "", flagged: false };
  const str = String(raw).trim();
  const m = str.match(/^(\d+(?:\.\d+)?)\s*(.*)$/);
  if (m) return { qty: parseFloat(m[1]), uom: m[2].trim(), flagged: false };
  return { qty: "", uom: str, flagged: true };
}

// Parses numeric cells robustly: strips commas and common currency prefixes (₹, Rs., INR).
function parseNumeric(raw) {
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : NaN;
  const cleaned = String(raw ?? "")
    .replace(/[,]/g, "")
    .replace(/^\s*(?:₹|rs\.?|inr)\s*/i, "")
    .trim();
  if (!cleaned) return NaN;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : NaN;
}

// Normalizes GST to a percentage (e.g. 18). Converts fractional sheets (0.18 -> 18).
function normalizeGst(raw) {
  if (raw === null || raw === undefined || raw === "") return "";
  const gstParsed = parseNumeric(String(raw).replace("%", ""));
  if (Number.isNaN(gstParsed)) return "";
  return gstParsed > 0 && gstParsed < 1 ? Math.round(gstParsed * 10000) / 100 : gstParsed;
}

function buildItems(aoa, headerRow, map, combined, appendRemarks, repeatMode = "overall") {
  const items = [];
  for (let r = headerRow + 1; r < aoa.length; r++) {
    const row = aoa[r] || [];
    const materialRaw = map.material != null ? row[map.material] : "";
    const slnoRaw = map.slno != null ? row[map.slno] : "";
    const qtyRaw = map.qty != null ? row[map.qty] : "";
    const uomRawSep = map.uom != null ? row[map.uom] : "";
    const remarksRaw = map.remarks != null ? row[map.remarks] : "";
    const brandRaw = map.brand != null ? row[map.brand] : "";
    const rateRaw = map.rate != null ? row[map.rate] : "";
    const gstRaw = map.gst != null ? row[map.gst] : "";
    const materialStr = String(materialRaw ?? "").trim();
    const hasAnyData =
      materialStr !== "" || String(qtyRaw ?? "").trim() !== "" || String(slnoRaw ?? "").trim() !== "";

    if (!hasAnyData) continue;

    let qty = "";
    let uom = "";
    let flagged = false;
    if (combined) {
      const parsed = parseQtyUom(qtyRaw);
      qty = parsed.qty;
      uom = parsed.uom;
      flagged = parsed.flagged;
    } else {
      const n = parseNumeric(qtyRaw);
      qty = Number.isNaN(n) ? "" : n;
      uom = String(uomRawSep ?? "").trim();
    }
    if (qty === "") flagged = true; // no usable quantity (column missing, blank cell, or unparsable) — always surface it

    let material = materialStr;
    if (uom === "") {
      const extracted = extractEmbeddedUom(material);
      if (extracted) {
        material = extracted.name;
        uom = extracted.uom;
      }
    }
    const brandStr = String(brandRaw ?? "").trim();
    if (brandStr !== "" && material !== "") {
      material = `${brandStr}-${material}`;
    }
    if (appendRemarks && remarksRaw && String(remarksRaw).trim() !== "") {
      material = `${material} (${String(remarksRaw).trim()})`;
    }
    if (material === "" && qty === "") continue;
    const rateNum = parseNumeric(rateRaw);
    const rate = Number.isNaN(rateNum) ? "" : rateNum;
    const gst = normalizeGst(gstRaw);
    items.push({ material, qty, uom, rate, gst, flagged });
  }
  return repeatMode === "merge" ? mergeDuplicateItems(items) : items;
}

// "Duplicate" mode: collapses repeated items into one line. Two rows count as the
// same item when name (case/spacing-insensitive), unit and GST% all match — the same
// name in a different unit (e.g. PAC vs NOS) can't be summed, so it stays separate.
// Quantities are added up. The merged rate is the quantity-weighted average of the
// rows that had a rate, so rate x total qty equals the sum of the original amounts
// (identical rates simply stay as-is). First-appearance order is kept.
function mergeDuplicateItems(list) {
  const norm = (s) => String(s ?? "").toLowerCase().replace(/\s+/g, " ").trim();
  const groups = new Map();
  for (const it of list) {
    const key = `${norm(it.material)}|${norm(it.uom)}|${it.gst === "" || it.gst == null ? "" : Number(it.gst)}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(it);
  }
  return [...groups.values()].map((rows) => {
    if (rows.length === 1) return rows[0];
    const first = rows[0];
    const qtyRows = rows.filter((r) => r.qty !== "" && !Number.isNaN(Number(r.qty)));
    const totalQty = qtyRows.reduce((s, r) => s + Number(r.qty), 0);
    const rated = rows.filter((r) => r.rate !== "" && r.rate != null && !Number.isNaN(Number(r.rate)));
    let rate = "";
    if (rated.length > 0) {
      const ratedQty = rated.reduce((s, r) => s + (Number(r.qty) || 0), 0);
      rate = ratedQty > 0
        ? rated.reduce((s, r) => s + (Number(r.qty) || 0) * Number(r.rate), 0) / ratedQty
        : Number(rated[0].rate);
      rate = Math.round(rate * 100) / 100;
    }
    return {
      material: first.material,
      qty: qtyRows.length > 0 ? Math.round(totalQty * 1000) / 1000 : "",
      uom: first.uom,
      rate,
      gst: first.gst,
      flagged: qtyRows.length === 0,
    };
  });
}

// Overall / Duplicate selector shown in Step 2 (spreadsheets) and Step 3 (PDF/photo).
function RepeatModePicker({ value, onChange, overallCount, shownCount, note }) {
  const opts = [
    { id: "overall", title: "Overall", desc: "Show every row exactly as it appears in the file." },
    { id: "merge", title: "Duplicate", desc: "Merge repeated items into one line — quantities are added up and the rate is carried over (weighted average if the rates differ)." },
  ];
  return (
    <div className="mt-4 rounded p-3" style={{ border: `1px solid ${C.border}`, backgroundColor: C.paper }}>
      <div className="text-sm mb-2" style={{ fontWeight: 600 }}>Repeated items</div>
      <div className="flex flex-col gap-2">
        {opts.map((o) => (
          <label key={o.id} className="flex items-start gap-2 text-sm cursor-pointer">
            <input type="radio" name="repeatMode" className="mt-1" checked={value === o.id} onChange={() => onChange(o.id)} />
            <span>
              <span style={{ fontWeight: 600 }}>{o.title}</span>
              <span style={{ color: C.muted }}> — {o.desc}</span>
            </span>
          </label>
        ))}
      </div>
      {value === "merge" && (
        <div className="text-xs mt-2" style={{ color: C.muted }}>
          {overallCount} rows merged into {shownCount} unique item{shownCount === 1 ? "" : "s"}.
        </div>
      )}
      {note && <div className="text-xs mt-1" style={{ color: C.muted }}>{note}</div>}
    </div>
  );
}

function formatDateDMY(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}

// ---------- ExcelJS is loaded from CDN at generate-time ----------
// The 'xlsx' (SheetJS Community Edition) library used elsewhere in this file cannot
// write cell styles back into a file — it silently drops fonts, fills and colors on
// write, which is why earlier output came out as plain text. ExcelJS preserves the
// template's exact formatting: setting a cell's .value leaves its existing font/fill/
// border untouched, and duplicateRow()/spliceRows() carry row styling along with them.
let excelJsPromise = null;
function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  if (excelJsPromise) return excelJsPromise;
  excelJsPromise = new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
    script.onload = () => {
      if (window.ExcelJS) return resolve(window.ExcelJS);
      excelJsPromise = null;
      reject(new Error("ExcelJS failed to load"));
    };
    script.onerror = () => {
      excelJsPromise = null;
      reject(new Error("ExcelJS failed to load"));
    };
    document.head.appendChild(script);
  });
  return excelJsPromise;
}

// ---------- PDF is loaded via pdf.js from CDN, rendered to page images, then sent
// (via our own /api/extract-pdf serverless function, which keeps the API key on the
// server) to extract line items. This covers both typed tables (e.g. a supplier's
// item list) and photographed/handwritten requisition notes.
let pdfJsPromise = null;
function loadPdfJs() {
  if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
  if (pdfJsPromise) return pdfJsPromise;
  pdfJsPromise = new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.min.js";
    script.onload = () => {
      if (!window.pdfjsLib) {
        pdfJsPromise = null;
        return reject(new Error("pdf.js failed to load"));
      }
      window.pdfjsLib.GlobalWorkerOptions.workerSrc =
        "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js";
      resolve(window.pdfjsLib);
    };
    script.onerror = () => {
      pdfJsPromise = null;
      reject(new Error("pdf.js failed to load"));
    };
    document.head.appendChild(script);
  });
  return pdfJsPromise;
}

// No page cap: the PDF is opened once, then pages are rendered and sent to the AI in
// small batches (see extractItemsFromPdfDocument), so 55-, 120- or 200-page files all
// work. Rendering per batch (instead of all pages up front) keeps memory flat.
async function openPdf(arrayBuffer) {
  const pdfjsLib = await loadPdfJs();
  return pdfjsLib.getDocument({ data: arrayBuffer }).promise;
}

async function renderPdfPages(pdf, from, to) {
  const images = [];
  for (let i = from; i <= to; i++) {
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale: 1.6 });
    const canvas = document.createElement("canvas");
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    // JPEG at 0.85 keeps each request body small (a full-res PNG page can be 2-4x larger).
    images.push(canvas.toDataURL("image/jpeg", 0.85).split(",")[1]);
    canvas.width = 0; // release the canvas bitmap right away
    canvas.height = 0;
    page.cleanup();
  }
  return images;
}

const MAX_IMAGE_DIM = 1600;

// A photographed/scanned item list (.jpg/.png/.webp) is read the same way a
// PDF page is: downscale to a sane max dimension (phone photos can be huge)
// and re-encode as JPEG, so the payload sent to /api/extract-pdf stays small
// and consistent regardless of the source camera's resolution.
// Uses a data: URI (FileReader.readAsDataURL) rather than a blob: URL — some
// sandboxed preview environments block blob: URLs as <img> sources, which
// silently fails every image upload while PDFs (rendered straight to canvas
// by pdf.js, no <img>/blob involved) keep working.
function imageFileToPageImage(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Couldn't read this image file."));
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        let { width, height } = img;
        if (width > MAX_IMAGE_DIM || height > MAX_IMAGE_DIM) {
          const scale = MAX_IMAGE_DIM / Math.max(width, height);
          width = Math.round(width * scale);
          height = Math.round(height * scale);
        }
        const canvas = document.createElement("canvas");
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, width, height);
        ctx.drawImage(img, 0, 0, width, height);
        resolve(canvas.toDataURL("image/jpeg", 0.85).split(",")[1]);
      };
      img.onerror = () => reject(new Error("Couldn't read this image file."));
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}


// AI calls go to /api/extract-pdf, which keeps the API key on the server.
class TruncatedReplyError extends Error {}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// One request for a small batch of page images. Retries transient failures
// (rate limits / overloaded / 5xx) with backoff, but not a hit usage limit, which
// won't clear by retrying. Throws TruncatedReplyError if the reply was cut off or
// wasn't valid JSON, so the caller can split the batch and try again.
async function extractItemsFromPdf(images) {
  let data;
  for (let attempt = 0; ; attempt++) {
    let response;
    try {
      response = await fetch("/api/extract-pdf", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ kind: "pages", images }),
      });
    } catch (netErr) {
      if (attempt < 3) { await sleep(2000 * 2 ** attempt); continue; }
      throw new Error("Network error while contacting the server.");
    }
    // Too large for the server's request limit: split the batch and retry.
    if (response.status === 413) throw new TruncatedReplyError("These pages are too large to send together.");
    try {
      data = await response.json();
    } catch {
      if (attempt < 3 && response.status >= 500) { await sleep(2000 * 2 ** attempt); continue; }
      throw new Error(`Server returned an unreadable response (status ${response.status}).`);
    }
    if (response.ok) break;
    const transient = response.status === 429 || response.status >= 500;
    if (transient && attempt < 3) { await sleep(5000 * 2 ** attempt); continue; }
    throw new Error(data?.error || `Request failed (status ${response.status}).`);
  }

  const text = data.text || "";
  if (data.truncated) throw new TruncatedReplyError("Reply was cut off.");
  const clean = text.replace(/```json|```/g, "").trim();
  let rows;
  try {
    rows = JSON.parse(clean);
  } catch {
    throw new TruncatedReplyError("Couldn't parse the model's response as JSON.");
  }
  let billTo = null;
  if (rows && !Array.isArray(rows) && Array.isArray(rows.items)) {
    const b = rows.bill_to;
    if (b && typeof b === "object") {
      const trimStr = (v) => String(v ?? "").trim();
      billTo = { company: trimStr(b.company), address: trimStr(b.address), name: trimStr(b.name), mobile: trimStr(b.mobile), email: trimStr(b.email) };
      if (!Object.values(billTo).some(Boolean)) billTo = null;
    }
    rows = rows.items;
  }
  if (!Array.isArray(rows)) throw new Error("Unexpected response shape");
  const items = rows.map(([desc, qty, uom, rate, gst]) => {
    const material = String(desc ?? "").trim();
    const qtyNum = qty === null || qty === undefined || qty === "" ? "" : parseNumeric(qty);
    const flagged = qtyNum === "" || Number.isNaN(qtyNum);
    const rateNum = rate === null || rate === undefined || rate === "" ? NaN : parseNumeric(rate);
    return {
      material,
      qty: flagged ? "" : qtyNum,
      uom: String(uom ?? "").trim(),
      rate: Number.isNaN(rateNum) ? "" : rateNum,
      gst: normalizeGst(gst),
      flagged,
    };
  }).filter((it) => it.material !== "");
  return { items, billTo };
}

// If a batch's reply is cut off or unparsable, split it in half and retry each half
// (down to a single page) so a dense page range never silently loses items.
async function extractBatchWithSplit(images) {
  try {
    return await extractItemsFromPdf(images);
  } catch (err) {
    if (err instanceof TruncatedReplyError && images.length > 1) {
      const mid = Math.ceil(images.length / 2);
      const a = await extractBatchWithSplit(images.slice(0, mid));
      const b = await extractBatchWithSplit(images.slice(mid));
      return { items: [...a.items, ...b.items], billTo: a.billTo || b.billTo };
    }
    throw err;
  }
}

const PDF_BATCH_PAGES = 3; // pages per AI request
const PDF_CONCURRENCY = 3; // requests in flight at once

// Reads EVERY page of an opened PDF: renders pages in batches of PDF_BATCH_PAGES,
// runs a few batches in parallel, and stitches the results back together in page
// order. onProgress(pagesDone, totalPages) drives the progress bar. If any batch
// fails for good, the whole read fails with the page range named, so a partial list
// is never passed off as complete.
async function extractItemsFromPdfDocument(pdf, onProgress) {
  const total = pdf.numPages;
  const batches = [];
  for (let from = 1; from <= total; from += PDF_BATCH_PAGES) {
    batches.push([from, Math.min(from + PDF_BATCH_PAGES - 1, total)]);
  }
  const results = new Array(batches.length);
  let next = 0;
  let pagesDone = 0;
  let failure = null;
  onProgress && onProgress(0, total);

  const worker = async () => {
    while (!failure) {
      const idx = next++;
      if (idx >= batches.length) return;
      const [from, to] = batches[idx];
      try {
        const images = await renderPdfPages(pdf, from, to);
        results[idx] = await extractBatchWithSplit(images);
        pagesDone += to - from + 1;
        onProgress && onProgress(pagesDone, total);
      } catch (err) {
        failure = failure || new Error(`${err?.message || "Unknown error"} (stopped at pages ${from}-${to} of ${total})`);
        return;
      }
    }
  };
  await Promise.all(Array.from({ length: Math.min(PDF_CONCURRENCY, batches.length) }, worker));
  if (failure) throw failure;
  // The buyer's details sit on the first page that shows them, so take the earliest.
  return { items: results.flatMap((r) => r.items), billTo: results.map((r) => r.billTo).find(Boolean) || null };
}

// ---------- AI-assisted split for a messy SPREADSHEET sheet (Step 2) ----------
// Unlike the PDF/photo path above, this sends the sheet's own raw rows as plain
// text (no images) — used when a sheet's item/qty/unit columns couldn't be
// reliably auto-mapped, e.g. everything is combined in one cell or scattered
// across columns in an inconsistent way that plain header-keyword matching can't
// untangle. Calls the same /api/extract-pdf endpoint as extractItemsFromPdf, just with text input.
const SHEET_SPLIT_MAX_ROWS = 500; // guard against sending a pathologically large sheet

function sheetRowsToPlainText(rows) {
  return rows
    .map((row, i) => {
      const cells = (row || []).map((c) => (c === undefined || c === null || c === "" ? "" : String(c).trim()));
      return `${i}: ${cells.join(" | ")}`;
    })
    .join("\n");
}


async function extractSheetWithAI(rows, headerRow) {
  const dataRows = rows.slice(0, SHEET_SPLIT_MAX_ROWS);
  const response = await fetch("/api/extract-pdf", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ kind: "sheet", headerRow, table: sheetRowsToPlainText(dataRows) }),
  });

  let data;
  try {
    data = await response.json();
  } catch {
    throw new Error(`Server returned an unreadable response (status ${response.status}).`);
  }
  if (!response.ok) throw new Error(data?.error || `Request failed (status ${response.status}).`);
  if (data.truncated) throw new Error("The AI reply was cut off. Try a smaller sheet.");

  const text = data.text || "";
  const clean = text.replace(/```json|```/g, "").trim();
  let rowsOut;
  try {
    rowsOut = JSON.parse(clean);
  } catch {
    throw new Error("Couldn't parse the model's response as JSON.");
  }
  if (!Array.isArray(rowsOut)) throw new Error("Unexpected response shape");

  return rowsOut
    .map(([rowIndex, desc, qty, uom, rate, gst]) => {
      const material = String(desc ?? "").trim();
      const qtyNum = qty === null || qty === undefined || qty === "" ? "" : parseNumeric(qty);
      const flagged = qtyNum === "" || Number.isNaN(qtyNum);
      const rateNum = rate === null || rate === undefined || rate === "" ? NaN : parseNumeric(rate);
      return {
        rowIndex: Number(rowIndex),
        material,
        qty: flagged ? "" : qtyNum,
        uom: String(uom ?? "").trim(),
        rate: Number.isNaN(rateNum) ? "" : rateNum,
        gst: normalizeGst(gst),
        flagged,
      };
    })
    .filter((it) => it.material !== "" && Number.isInteger(it.rowIndex));
}

// Appends three new columns ("Item (AI split)" / "Qty (AI split)" / "Unit (AI split)")
// onto a copy of the sheet's rows, filled in from the AI's per-row parse, without
// touching any existing column. Returns the new rows plus the indices of the three
// new columns so the caller can auto-map material/qty/uom straight onto them.
function appendAiSplitColumns(rows, headerRow, parsedByRowIndex) {
  const width = Math.max(1, ...rows.map((r) => (r ? r.length : 0)));
  const itemCol = width;
  const qtyCol = width + 1;
  const uomCol = width + 2;
  const nextRows = rows.map((row, i) => {
    const base = row ? row.slice() : [];
    while (base.length < width) base.push("");
    if (i === headerRow) {
      base[itemCol] = "Item (AI split)";
      base[qtyCol] = "Qty (AI split)";
      base[uomCol] = "Unit (AI split)";
      return base;
    }
    const p = parsedByRowIndex.get(i);
    base[itemCol] = p ? p.material : "";
    base[qtyCol] = p && p.qty !== "" ? p.qty : "";
    base[uomCol] = p ? p.uom : "";
    return base;
  });
  return { rows: nextRows, itemCol, qtyCol, uomCol };
}

function base64ToArrayBuffer(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

// ---------- build the final workbook from the embedded template ----------
// The two people who can sign a quotation. Keyed by the value stored in formInfo.signatory.
const SIGNATORIES = {
  rajesh: { name: "Rajesh", designation: "Marketing Manager", number: "+91 98407 46553" },
  saravanan: { name: "Saravanan", designation: "Marketing Manager", number: "+91 72008 00040" },
};

// Excel sheet names: max 31 chars, and can't contain \ / ? * [ ] : — and must be
// unique within the workbook. This sanitizes a proposed name and de-dupes it against
// names already handed out (tracked via `used`).
function sanitizeSheetName(rawName, fallback, used) {
  let base = String(rawName || fallback || "Sheet")
    .replace(/[\\/?*[\]:]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!base) base = fallback || "Sheet";
  let candidate = base.slice(0, 31).trim();
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${n})`;
    candidate = `${base.slice(0, Math.max(1, 31 - suffix.length)).trim()}${suffix}`;
    n++;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

// Clones a worksheet (values, styles, column widths, row heights, merges) into a new
// tab of the SAME workbook. ExcelJS has no built-in "duplicate worksheet" call, and
// copying a worksheet's internal .model across two different Workbook instances would
// leave its style references pointing at the wrong workbook's style table — so this
// only ever clones within one workbook, where cell.style assignment re-registers
// correctly against that workbook's own style manager.
function cloneWorksheetWithinWorkbook(wb, sourceWs, newName) {
  const newWs = wb.addWorksheet(newName, {
    views: sourceWs.views,
    pageSetup: sourceWs.pageSetup,
  });

  const colCount = sourceWs.columnCount || sourceWs.actualColumnCount || 20;
  for (let c = 1; c <= colCount; c++) {
    const srcCol = sourceWs.getColumn(c);
    if (srcCol && srcCol.width) newWs.getColumn(c).width = srcCol.width;
  }

  const rowCount = sourceWs.rowCount || sourceWs.actualRowCount || 0;
  for (let r = 1; r <= rowCount; r++) {
    const srcRow = sourceWs.getRow(r);
    const dstRow = newWs.getRow(r);
    if (srcRow.height) dstRow.height = srcRow.height;
    const width = Math.max(srcRow.cellCount || 0, colCount);
    for (let c = 1; c <= width; c++) {
      const srcCell = srcRow.getCell(c);
      const dstCell = dstRow.getCell(c);
      dstCell.value = srcCell.value;
      dstCell.style = srcCell.style;
    }
    dstRow.commit();
  }

  const merges = (sourceWs.model && sourceWs.model.merges) || [];
  merges.forEach((m) => {
    try {
      newWs.mergeCells(m);
    } catch (e) {
      /* already merged as part of a wider range, fine */
    }
  });

  return newWs;
}

// Fills ONE worksheet (already holding the template's pristine layout) with one
// sheet's worth of items + the shared quotation header/footer info. Extracted so the
// same fill logic can run once per tab when a source workbook has multiple sheets.
function fillQuotationSheet(ws, items, formInfo) {
  // ---- header block ----
  const addressLines = (formInfo.toAddress || "")
    .split("\n")
    .map((s) => s.trim())
    .filter(Boolean)
    .slice(0, 3);
  const mobile = (formInfo.toMobile || "").trim();
  const email = (formInfo.toEmail || "").trim();
  const contactName = (formInfo.toName || "").trim();
  const contactLine = [mobile && `Mobile Number: ${mobile}`, email && `Email :${email}`]
    .filter(Boolean)
    .join("  ");
  const dateStr = formatDateDMY(formInfo.date);
  const category = formInfo.category.trim() || "Items";
  ws.getCell("D2").value = (formInfo.toCompany || "").trim();
  ws.getCell("D3").value = addressLines[0] || "";
  ws.getCell("D4").value = addressLines[1] || "";
  ws.getCell("D5").value = addressLines[2] || "";
  ws.getCell("D6").value = contactName ? `Name : ${contactName}` : "";
  ws.getCell("D7").value = contactLine;
  ws.getCell("H8").value = `Date:${dateStr}`;
  ws.getCell("A10").value = `Subject: Quotation for Supply of ${category} Products`;
  ws.getCell("A14").value = `your requirement of  ${category} .`;

  // ---- data rows: template ships with 17 pre-styled rows (excel rows 17-33) ----
  const N = items.length;
  const BASE = 17;
  const rowShift = N - BASE; // how far every row below the item table has moved
  if (N < BASE) {
    const removeCount = BASE - N;
    const startRow = 17 + N;
    ws.spliceRows(startRow, removeCount);
  } else if (N > BASE) {
    const insertCount = N - BASE;
    ws.duplicateRow(33, insertCount, true); // clones row 33's styling onto the new rows
  }

  // ---- footer merges: row insertion/removal moves the footer's *values* correctly,
  // but ExcelJS's duplicateRow()/spliceRows() never touch merge-cell metadata, so the
  // sheet ends up with merges still pointing at the template's original row numbers
  // instead of the row those merges' content actually shifted to. Re-declare the
  // merges explicitly at their true, shifted positions (see the two-phase fix below).
  // Each entry is [startRow, endRow] at the template's BASE-item baseline; most are
  // single rows, but the contact-us line merges across two rows (41-42) in this format.
  if (rowShift !== 0) {
    const footerRanges = [
      [36, 36], // TERMS AND CONDITIONS
      [37, 37], // 1. Delivery
      [38, 38], // 2. Payment terms
      [39, 39], // 3. Order cancellation
      [40, 40], // 4. Delivery timeline
      [41, 42], // contact-us line, merged across two rows
    ];
    // Phase 1: clear every stale merge at the ORIGINAL (pre-shift) positions first.
    // duplicateRow()/spliceRows() shift cell VALUES correctly but never touch merge
    // metadata, so these ranges are still "merged" at their pre-shift row numbers
    // no matter how far the content below them has actually moved.
    footerRanges.forEach(([start, end]) => {
      try { ws.unMergeCells(`A${start}:I${end}`); } catch (e) { /* wasn't merged, fine */ }
    });
    // Phase 2: merge every range at its shifted target, only once ALL originals are
    // cleared. This must be a separate pass — footerRanges' own shifted targets can
    // land on another entry's original row, so merging inside the same loop that
    // still had unprocessed originals below it would immediately wipe out a merge
    // this pass had just created.
    footerRanges.forEach(([start, end]) => {
      const ns = start + rowShift;
      const ne = end + rowShift;
      ws.mergeCells(`A${ns}:I${ne}`);
      // ExcelJS's mergeCells() silently overwrites EVERY cell in the range with the
      // top-left (master) cell's style, including cells that previously had their
      // own distinct border — which wipes out the box's right-edge border, since in
      // this template only the rightmost (I) column carries it, not the master (A)
      // cell. Re-apply it to the master cell so it survives the merge's style-fan-out.
      const masterCell = ws.getCell(`A${ns}`);
      masterCell.border = { ...masterCell.border, right: { style: "medium" } };
    });
  }

  // ---- authorised signatory ----
  const sig = SIGNATORIES[formInfo.signatory] || SIGNATORIES.rajesh;
  ws.getCell(`A${47 + rowShift}`).value = `Name: ${sig.name}`;
  ws.getCell(`A${48 + rowShift}`).value = `Designation : ${sig.designation}`;
  ws.getCell(`A${49 + rowShift}`).value = `Number: ${sig.number}`;
  const contactNum = sig.number.replace(/^\+91\s*/, "");
  ws.getCell(`A${41 + rowShift}`).value = `If you have any doubt about this price quote, please feel free to contact ${contactNum}`;

  items.forEach((it, i) => {
    const r = 17 + i;
    ws.getCell(`A${r}`).value = i + 1;
    ws.getCell(`B${r}`).value = it.material;
    ws.getCell(`C${r}`).value = it.uom;
    ws.getCell(`D${r}`).value = it.qty === "" ? null : Number(it.qty);
    const rateNum = it.rate === "" || it.rate === undefined || it.rate === null ? NaN : Number(it.rate);
    ws.getCell(`E${r}`).value = Number.isNaN(rateNum) ? null : rateNum; // Basic Rate — filled if a Rate/Price column was mapped, else left blank
    ws.getCell(`F${r}`).value = { formula: `D${r}*E${r}` };
    let gstNum = it.gst === "" || it.gst === undefined || it.gst === null ? NaN : Number(it.gst);
    if (!Number.isNaN(gstNum)) gstNum = gstNum / 100; // items hold a percent (18, 5, 0); the sheet cell wants the fraction (0.18)
    ws.getCell(`G${r}`).value = Number.isNaN(gstNum) ? 0.18 : gstNum; // GST% — the item's own value (0% included), else defaults to 18%
    ws.getCell(`H${r}`).value = { formula: `F${r}*G${r}` };
    ws.getCell(`I${r}`).value = { formula: `F${r}+H${r}` };
  });

  const sumR = 17 + N;
  ws.getCell(`I${sumR}`).value = { formula: `SUM(I17:I${sumR - 1})` };
}

// ---- build the final workbook, one quotation tab per source sheet ----
// sheetResults: [{ name, items }, ...] — one entry per source sheet, in order.
async function buildMultiWorkbookAsync(sheetResults, formInfo) {
  const ExcelJSLib = await loadExcelJS();
  const wb = new ExcelJSLib.Workbook();
  await wb.xlsx.load(base64ToArrayBuffer(TEMPLATE_B64));
  const templateWs = wb.worksheets[0];

  const usedNames = new Set();
  const names = sheetResults.map((res, i) =>
    sanitizeSheetName(
      res.name ? `Quotation - ${res.name}` : `Quotation ${i + 1}`,
      `Quotation ${i + 1}`,
      usedNames
    )
  );

  // Give the template sheet a throwaway temporary name first, so cloning from it
  // below can never collide with one of the final tab names we just generated.
  templateWs.name = `__template__${Date.now()}`;

  // Clone pristine (unfilled) copies for every sheet after the first, BEFORE any
  // filling happens — filling mutates row count via spliceRows/duplicateRow, so the
  // template must stay untouched until all the clones exist.
  const worksheets = [templateWs];
  for (let i = 1; i < sheetResults.length; i++) {
    worksheets.push(cloneWorksheetWithinWorkbook(wb, templateWs, names[i]));
  }
  templateWs.name = names[0];

  worksheets.forEach((ws, i) => fillQuotationSheet(ws, sheetResults[i].items, formInfo));

  return wb.xlsx.writeBuffer();
}

function downloadArrayBuffer(buffer, fileName) {
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ---------- UI bits ----------
function StepDot({ n, active, done }) {
  return (
    <div className="flex items-center gap-2">
      <div
        className="flex items-center justify-center rounded-full w-7 h-7 text-sm"
        style={{
          backgroundColor: done ? C.ink : active ? C.gold : C.paperDark,
          color: done || active ? "#fff" : C.muted,
          border: `1px solid ${done ? C.ink : active ? C.gold : C.border}`,
        }}
      >
        {done ? <Check size={14} /> : n}
      </div>
    </div>
  );
}

function Field({ label, hint, children }) {
  return (
    <label className="block mb-4">
      <div className="text-sm mb-1" style={{ color: C.text, fontWeight: 600 }}>{label}</div>
      {hint && <div className="text-xs mb-1" style={{ color: C.muted }}>{hint}</div>}
      {children}
    </label>
  );
}

const selectStyle = {
  border: `1px solid ${C.border}`,
  backgroundColor: "#fff",
  color: C.text,
};

// ---------- customer auto-detection & searchable picker ----------
const COMPANY_STOP_WORDS = new Set([
  "po", "purchase", "order", "orders", "quotation", "quote", "quotes", "bill", "invoice", "inv",
  "sales", "sale", "salesbill", "list", "item", "items", "sheet", "sheet1", "sheet2", "sheet3",
  "copy", "final", "updated", "new", "revised", "rev", "resized", "draft", "temp", "tmp",
  "pdf", "xlsx", "xls", "csv", "png", "jpg", "jpeg", "webp", "qty", "quantity", "req", "request",
  "requirement", "requirements", "rfq", "enquiry", "inquiry", "indent", "material", "materials",
  "product", "products", "cartridge", "cartridges", "toner", "toners", "stationery", "stationary",
  "housekeeping", "pantry", "consumables", "consumable", "office", "supply", "supplies", "orderlist",
  "rate", "price", "gst", "tax", "april", "may", "june", "july", "august", "september", "october",
  "november", "december", "apr", "jun", "jul", "aug", "sep", "sept", "oct", "nov", "dec", "jan",
  "feb", "mar", "january", "february", "march", "details", "detail", "report", "summary", "tracker",
  "dispatch", "format", "template", "sample", "v1", "v2", "v3", "v4", "v5", "v6", "v7", "v8", "v9",
  "date", "no", "number", "num", "ref", "for", "from", "to", "of", "and", "the",
]);

const LEGAL_SUFFIX_WORDS = new Set([
  "pvt", "private", "ltd", "limited", "llp", "inc", "corp", "corporation", "co", "company",
  "m", "s", "ms", "the", "india", "indian",
]);

function normPhoneDigits(s) {
  const digits = String(s ?? "").replace(/\D/g, "");
  return digits.length >= 10 ? digits.slice(-10) : "";
}

function stripCompanySuffix(s) {
  const tokens = normHistoryKey(s)
    .split(" ")
    .filter((t) => t && !LEGAL_SUFFIX_WORDS.has(t));
  return tokens.join(" ");
}

function isOwnCompanyText(s) {
  return /office\s*bazz?ar/i.test(String(s ?? ""));
}

function cleanFilenameToClue(raw) {
  let s = String(raw ?? "")
    .replace(/\.[^/.]+$/, "") // drop extension
    .replace(/\([^)]*\)/g, " ") // drop (1), (copy)
    .replace(/\b\d{1,4}[.\-_\/]\d{1,2}[.\-_\/]\d{1,4}\b/g, " ") // drop dates
    .replace(/[^a-zA-Z0-9& ]+/g, " ") // turn underscores/dashes/punctuation into spaces first
    .replace(/\b[cCrR]\d{1,4}\b/g, " ") // drop cell refs like C18, C254
    .replace(/\s+/g, " ")
    .trim();
  const kept = s
    .split(" ")
    .filter((w) => {
      const lw = w.toLowerCase();
      if (!lw) return false;
      if (/^\d+$/.test(lw)) return false;
      if (COMPANY_STOP_WORDS.has(lw)) return false;
      if (lw.length === 1 && lw !== "a") return false;
      return true;
    });
  return kept.join(" ").trim();
}

function extractCluesFromExcel(aoa, headerRow, sourceName, sheetName) {
  const labeled = [];
  const standalone = [];
  const emails = [];
  const phones = [];

  if (Array.isArray(aoa) && aoa.length > 0) {
    const scanEnd = Math.min(Math.max(headerRow, 0), 15);
    const labelRe = /^(?:customer|company|party|client|buyer|bill\s*to|billed\s*to|ship\s*to|account|m\/s\.?|to)(?:\s+name)?\s*[:\-]?\s*(.*)$/i;
    for (let r = 0; r < scanEnd; r++) {
      const row = aoa[r] || [];
      for (let c = 0; c < row.length; c++) {
        const val = String(row[c] ?? "").trim();
        if (!val || isOwnCompanyText(val)) continue;

        const emailMatches = val.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g);
        if (emailMatches) emails.push(...emailMatches);
        const phoneMatch = val.match(/(?:\+?91[\s\-]?)?[6-9]\d{9}\b/);
        if (phoneMatch) phones.push(phoneMatch[0]);

        const m = val.match(labelRe);
        if (m) {
          let rest = String(m[1] ?? "").trim();
          if (!rest && c + 1 < row.length) {
            for (let k = c + 1; k < Math.min(c + 4, row.length); k++) {
              const nextVal = String(row[k] ?? "").trim();
              if (nextVal) { rest = nextVal; break; }
            }
          }
          if (rest && !isOwnCompanyText(rest) && rest.length >= 2 && rest.length <= 100 && !/^(quotation|invoice|gst|date|address)/i.test(rest)) {
            labeled.push(rest);
          }
          continue;
        }

        // Skip generic titles, pure numbers, addresses with pin codes, phone-only cells
        if (
          val.length >= 3 &&
          val.length <= 80 &&
          /[a-zA-Z]{2,}/.test(val) &&
          !/^(?:quotation|proforma|estimate|tax\s*invoice|invoice|purchase\s*order|indent|sl\.?\s*no|date|gst(?:in)?|address|phone|mobile|email|chennai|tamil\s*nadu|bangalore|mumbai|hyderabad|delhi|subject|dear\s|kind\s*attn)/i.test(val) &&
          !/\b60\d{4}\b/.test(val) &&
          !val.includes("@")
        ) {
          standalone.push(val);
        }
      }
    }
  }

  const fileClue = cleanFilenameToClue(sourceName);
  const sheetClue = cleanFilenameToClue(sheetName);
  const filenameClues = [];
  if (fileClue && !isOwnCompanyText(fileClue) && fileClue.length >= 2) filenameClues.push(fileClue);
  if (sheetClue && !isOwnCompanyText(sheetClue) && sheetClue.length >= 3 && normHistoryKey(sheetClue) !== normHistoryKey(fileClue)) {
    filenameClues.push(sheetClue);
  }

  return { labeled, standalone, filenameClues, emails, phones };
}

function matchCustomerFromClues({ billTo, aoa, headerRow, sourceName, sheetName, customers }) {
  if (!Array.isArray(customers) || customers.length === 0) {
    return { status: "none", query: "", customer: null, matches: [], source: "" };
  }

  const sheetClues = extractCluesFromExcel(aoa, headerRow, sourceName, sheetName);
  const allEmails = [billTo?.email, ...sheetClues.emails]
    .map((e) => String(e ?? "").trim().toLowerCase())
    .filter(Boolean);
  const allPhones = [billTo?.mobile, ...sheetClues.phones]
    .map(normPhoneDigits)
    .filter(Boolean);

  // Build indexed customer records once per detection run.
  const indexed = customers.map((c) => {
    const n = normHistoryKey(c.name);
    const core = stripCompanySuffix(c.name);
    return {
      c,
      n,
      core,
      email: String(c.email ?? "").trim().toLowerCase(),
      phone: normPhoneDigits(c.mobile),
    };
  });

  // 1) Exact email / phone match (only if unambiguous).
  for (const em of allEmails) {
    const hits = indexed.filter((x) => x.email && x.email === em);
    if (hits.length === 1) return { status: "matched", query: hits[0].c.name, customer: hits[0].c, matches: [hits[0].c], source: "email" };
  }
  for (const ph of allPhones) {
    const hits = indexed.filter((x) => x.phone && x.phone === ph);
    if (hits.length === 1) return { status: "matched", query: hits[0].c.name, customer: hits[0].c, matches: [hits[0].c], source: "mobile" };
  }

  // Ordered text clues with confidence label.
  const textClues = [];
  if (billTo?.company && !isOwnCompanyText(billTo.company)) textClues.push({ text: billTo.company, source: "bill" });
  sheetClues.labeled.forEach((t) => textClues.push({ text: t, source: "header" }));
  sheetClues.standalone.forEach((t) => textClues.push({ text: t, source: "header" }));
  sheetClues.filenameClues.forEach((t) => textClues.push({ text: t, source: "filename" }));

  // 2) Exact normalized name match.
  for (const clue of textClues) {
    const cn = normHistoryKey(clue.text);
    if (!cn || cn.length < 2) continue;
    const hit = indexed.find((x) => x.n === cn);
    if (hit) return { status: "matched", query: clue.text, customer: hit.c, matches: [hit.c], source: clue.source };
  }

  // 3) Core name match (ignoring Pvt Ltd / Limited / LLP / etc.).
  for (const clue of textClues) {
    const core = stripCompanySuffix(clue.text);
    if (!core || core.length < 3) continue;
    const hits = indexed.filter((x) => x.core && x.core === core);
    if (hits.length === 1) return { status: "matched", query: clue.text, customer: hits[0].c, matches: [hits[0].c], source: clue.source };
    if (hits.length > 1 && hits.length <= 20) {
      return { status: "ambiguous", query: clue.text, customer: null, matches: hits.map((h) => h.c), source: clue.source };
    }
  }

  // 4) Whole-word phrase / first-token match for clean clues (e.g. "Sify" from "Sify Cartridge PO.xlsx").
  for (const clue of textClues) {
    const cn = normHistoryKey(clue.text);
    if (!cn || cn.length < 3) continue;
    const re = new RegExp(`(?:^| )${cn.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?: |$)`);
    const hits = indexed.filter((x) => re.test(x.n));
    if (hits.length === 1 && (clue.source === "bill" || clue.source === "header" || cn.length >= 4)) {
      return { status: "matched", query: clue.text, customer: hits[0].c, matches: [hits[0].c], source: clue.source };
    }
    if (hits.length >= 2 && hits.length <= 20) {
      return { status: "ambiguous", query: clue.text, customer: null, matches: hits.map((h) => h.c), source: clue.source };
    }
  }

  // If the file clearly had a billTo company name that isn't saved, pass it back as a hint.
  if (billTo?.company && !isOwnCompanyText(billTo.company)) {
    return { status: "not_in_db", query: billTo.company, customer: null, matches: [], source: "bill" };
  }
  return { status: "none", query: "", customer: null, matches: [], source: "" };
}

function rankCustomersForQuery(customers, rawQuery, limit = 40) {
  const q = normHistoryKey(rawQuery);
  if (!q) {
    return { items: customers.slice(0, limit), total: customers.length };
  }
  const tokens = q.split(" ").filter(Boolean);
  const scored = [];
  for (const c of customers) {
    const n = normHistoryKey(c.name);
    const mobile = String(c.mobile ?? "").toLowerCase();
    const email = String(c.email ?? "").toLowerCase();
    const hay = `${n} ${mobile} ${email}`;
    if (!tokens.every((t) => hay.includes(t))) continue;

    let rank = 3;
    if (n === q) rank = 0;
    else if (n.startsWith(q)) rank = 1;
    else if (tokens.every((t) => n.split(" ").some((w) => w.startsWith(t)))) rank = 2;
    scored.push({ c, rank });
  }
  scored.sort((a, b) => a.rank - b.rank || a.c.name.localeCompare(b.c.name));
  return { items: scored.slice(0, limit).map((s) => s.c), total: scored.length };
}

function CustomerSearchPicker({
  customers,
  loading,
  selectedCustomer,
  isAutoDetected,
  initialQuery,
  onSelectCustomer,
  onClearCustomer,
  highlightMissing,
}) {
  const [query, setQuery] = useState(initialQuery || "");
  const [open, setOpen] = useState(false);
  const [activeIdx, setActiveIdx] = useState(0);
  const [editing, setEditing] = useState(false);
  const wrapRef = useRef(null);
  const inputRef = useRef(null);

  // Sync pre-filled clue when auto-detection finds multiple branches.
  useEffect(() => {
    if (!selectedCustomer && initialQuery) {
      setQuery(initialQuery);
      setOpen(true);
      setActiveIdx(0);
    }
  }, [initialQuery, selectedCustomer]);

  // Reset editing mode when selection changes externally.
  useEffect(() => {
    if (selectedCustomer) {
      setEditing(false);
      setOpen(false);
    }
  }, [selectedCustomer?.id]);

  // Close dropdown on outside click.
  useEffect(() => {
    const onDocDown = (e) => {
      if (wrapRef.current && !wrapRef.current.contains(e.target)) {
        setOpen(false);
        if (selectedCustomer) setEditing(false);
      }
    };
    document.addEventListener("mousedown", onDocDown);
    return () => document.removeEventListener("mousedown", onDocDown);
  }, [selectedCustomer]);

  const { items: filtered, total } = useMemo(
    () => rankCustomersForQuery(customers, query, 40),
    [customers, query]
  );

  const pick = (c) => {
    setQuery("");
    setOpen(false);
    setEditing(false);
    setActiveIdx(0);
    onSelectCustomer(c);
  };

  if (selectedCustomer && !editing) {
    return (
      <div
        className="flex-1 px-3 py-2 rounded text-sm flex items-center justify-between gap-2 min-w-0"
        style={{ backgroundColor: C.card, border: `1px solid ${C.ink}` }}
      >
        <div className="flex items-center gap-2 min-w-0">
          <Check size={14} style={{ color: C.good, flexShrink: 0 }} />
          <span className="truncate" style={{ fontWeight: 600, color: C.inkDark }} title={selectedCustomer.name}>
            {selectedCustomer.name}
          </span>
          <span className="text-xs shrink-0" style={{ color: C.muted }}>
            ({selectedCustomer.product_count} item{Number(selectedCustomer.product_count) === 1 ? "" : "s"})
          </span>
          {isAutoDetected && (
            <span
              className="text-xs px-1.5 py-0.5 rounded shrink-0"
              style={{ backgroundColor: C.goldSoft, color: C.inkDark, fontWeight: 600 }}
            >
              Auto-detected
            </span>
          )}
        </div>
        <div className="flex items-center gap-1.5 shrink-0">
          <button
            type="button"
            onClick={() => {
              setQuery("");
              setEditing(true);
              setOpen(true);
              setActiveIdx(0);
              setTimeout(() => inputRef.current?.focus(), 0);
            }}
            className="text-xs underline px-1"
            style={{ color: C.ink, fontWeight: 600 }}
          >
            Change
          </button>
          <button
            type="button"
            onClick={() => {
              setQuery("");
              setEditing(false);
              setOpen(false);
              onClearCustomer();
            }}
            title="Clear selected customer"
            aria-label="Clear selected customer"
            className="p-0.5 rounded"
            style={{ color: C.muted }}
          >
            <X size={14} />
          </button>
        </div>
      </div>
    );
  }

  return (
    <div ref={wrapRef} className="relative flex-1 min-w-0">
      <div
        className="flex items-center gap-2 px-3 py-2 rounded text-sm"
        style={{
          backgroundColor: C.card,
          border: `1px solid ${open ? C.ink : highlightMissing ? C.gold : C.border}`,
        }}
      >
        <Search size={15} style={{ color: C.muted, flexShrink: 0 }} />
        <input
          ref={inputRef}
          type="text"
          value={query}
          disabled={loading}
          onFocus={() => setOpen(true)}
          onChange={(e) => {
            setQuery(e.target.value);
            setOpen(true);
            setActiveIdx(0);
          }}
          onKeyDown={(e) => {
            if (e.key === "ArrowDown") {
              e.preventDefault();
              setOpen(true);
              setActiveIdx((i) => Math.min(i + 1, Math.max(filtered.length - 1, 0)));
            } else if (e.key === "ArrowUp") {
              e.preventDefault();
              setActiveIdx((i) => Math.max(i - 1, 0));
            } else if (e.key === "Enter" && open && filtered[activeIdx]) {
              e.preventDefault();
              pick(filtered[activeIdx]);
            } else if (e.key === "Escape") {
              setOpen(false);
              if (selectedCustomer) setEditing(false);
            }
          }}
          placeholder={
            loading
              ? "Loading saved customers…"
              : customers.length === 0
                ? "No saved customers yet — upload purchase history"
                : `Search company name, mobile, or email… (${customers.length.toLocaleString()} saved)`
          }
          className="flex-1 outline-none bg-transparent text-sm min-w-0"
          style={{ color: C.text }}
          autoComplete="off"
        />
        {query ? (
          <button
            type="button"
            onClick={() => {
              setQuery("");
              setActiveIdx(0);
              inputRef.current?.focus();
            }}
            aria-label="Clear search text"
            style={{ color: C.muted }}
          >
            <X size={14} />
          </button>
        ) : (
          <button
            type="button"
            onClick={() => {
              setOpen((v) => !v);
              inputRef.current?.focus();
            }}
            aria-label="Toggle customer list"
            style={{ color: C.muted }}
          >
            <ChevronDown size={15} />
          </button>
        )}
      </div>

      {open && !loading && (
        <div
          className="absolute left-0 right-0 mt-1 rounded shadow-lg overflow-hidden z-30"
          style={{ backgroundColor: C.card, border: `1px solid ${C.border}`, maxHeight: 280, overflowY: "auto" }}
        >
          {customers.length === 0 ? (
            <div className="px-3 py-3 text-xs" style={{ color: C.muted }}>
              No saved customers yet. Upload history in Purchase History first.
            </div>
          ) : filtered.length === 0 ? (
            <div className="px-3 py-3 text-xs" style={{ color: C.muted }}>
              No saved customer matches "{query}". Leave blank to keep uploaded product names as-is.
            </div>
          ) : (
            <>
              {filtered.map((c, idx) => {
                const active = idx === activeIdx;
                return (
                  <button
                    key={c.id}
                    type="button"
                    onMouseEnter={() => setActiveIdx(idx)}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => pick(c)}
                    className="w-full text-left px-3 py-2 text-sm flex items-center justify-between gap-2"
                    style={{
                      backgroundColor: active ? C.goldSoft : C.card,
                      color: C.text,
                      borderBottom: idx < filtered.length - 1 ? `1px solid ${C.paperDark}` : "none",
                    }}
                  >
                    <div className="min-w-0">
                      <div className="truncate" style={{ fontWeight: 600, color: C.inkDark }}>
                        {c.name}
                      </div>
                      {(c.mobile || c.email) && (
                        <div className="text-xs truncate" style={{ color: C.muted }}>
                          {[c.mobile, c.email].filter(Boolean).join(" · ")}
                        </div>
                      )}
                    </div>
                    <span className="text-xs shrink-0" style={{ color: C.muted }}>
                      {c.product_count} item{Number(c.product_count) === 1 ? "" : "s"}
                    </span>
                  </button>
                );
              })}
              {total > filtered.length && (
                <div className="px-3 py-1.5 text-xs text-center" style={{ backgroundColor: C.paper, color: C.muted }}>
                  Showing first {filtered.length} of {total.toLocaleString()} — keep typing to narrow results
                </div>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
}

// ---------- purchase history modal (Neon Postgres) ----------
const HISTORY_KEYWORDS = {
  customer: ["customer", "client", "company", "party", "buyer", "customer name", "client name", "party name", "account", "billed to"],
  product: ["product", "product name", "item", "item name", "material", "particulars", "description", "goods"],
  uom: ["uom", "unit", "units", "measure"],
  rate: ["rate", "price", "unit price", "basic rate", "mrp"],
  gst: ["gst", "gst%", "gst %", "tax", "tax%"],
  date: ["bill date", "invoice date", "date", "inv date"],
  mobile: ["mobile", "phone", "contact", "tel", "cell"],
  email: ["email", "e-mail", "mail"],
};

function matchHistoryCategory(cellValue) {
  const t = norm(cellValue);
  if (!t) return null;
  const order = ["customer", "mobile", "email", "date", "uom", "gst", "rate", "product"];
  for (const cat of order) {
    if (cat === "uom" && ["price", "rate", "cost", "amount", "mrp"].some((d) => hasWord(t, d))) continue;
    if (cat === "rate" && ["gst", "tax", "vat", "amount", "total", "cost"].some((d) => hasWord(t, d))) continue;
    if (cat === "product" && ["type", "group", "amount", "total", "code"].some((d) => hasWord(t, d))) continue;
    if (HISTORY_KEYWORDS[cat].some((k) => hasWord(t, k))) return cat;
  }
  return null;
}

function detectHistoryHeaderRow(aoa) {
  let best = { row: 0, score: 0 };
  const limit = Math.min(25, aoa.length);
  for (let r = 0; r < limit; r++) {
    const cats = new Set();
    (aoa[r] || []).forEach((cell) => {
      const c = matchHistoryCategory(cell);
      if (c) cats.add(c);
    });
    if (cats.size > best.score) best = { row: r, score: cats.size };
  }
  return best.score >= 2 ? best.row : 0;
}

function autoMapHistory(aoa, headerRow) {
  const m = { customer: null, product: null, uom: null, rate: null, gst: null, date: null, mobile: null, email: null };
  (aoa[headerRow] || []).forEach((cell, i) => {
    const cat = matchHistoryCategory(cell);
    if (cat && m[cat] == null) m[cat] = i;
  });
  return m;
}

function isSummaryOrTotalLabel(text) {
  const t = norm(text);
  return !t || t === "total" || t === "sub total" || t === "subtotal" || t === "grand total" || t === "page total";
}

// Detects grouped ERP/Tally "Partywise/Itemwise" reports where each customer name sits
// alone in Column A above its product rows, with a Total row at the bottom of each group.
function detectGroupedPartywise(aoa, headerRow, map) {
  if (map.product == null || map.customer != null) return false;
  let partyHeaders = 0;
  let itemsAfterParty = 0;
  let seenParty = false;
  const limit = Math.min(aoa.length, headerRow + 400);
  for (let r = headerRow + 1; r < limit; r++) {
    const row = aoa[r] || [];
    const c0 = String(row[0] ?? "").trim();
    const restEmpty = row.slice(1).every((v) => String(v ?? "").trim() === "");
    if (c0 && restEmpty) {
      partyHeaders++;
      seenParty = true;
    } else if (seenParty) {
      const prod = String(row[map.product] ?? "").trim();
      if (prod && !isSummaryOrTotalLabel(prod)) itemsAfterParty++;
    }
    if (partyHeaders >= 2 && itemsAfterParty >= 1) return true;
  }
  return partyHeaders >= 1 && itemsAfterParty >= 1;
}

function parseHistoryIsoDate(raw) {
  if (raw === null || raw === undefined || raw === "") return "";
  if (typeof raw === "number" && Number.isFinite(raw)) {
    if (raw > 30000 && raw < 80000) {
      const dt = new Date(Date.UTC(1899, 11, 30) + raw * 86400000);
      if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
    }
    return "";
  }
  const s = String(raw).trim();
  if (!s) return "";
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`;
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
    return "";
  }
  const ts = Date.parse(s);
  return Number.isNaN(ts) ? "" : new Date(ts).toISOString().slice(0, 10);
}

function parseHistoryDateScore(raw) {
  const iso = parseHistoryIsoDate(raw);
  if (iso) return Date.parse(`${iso}T00:00:00Z`);
  return 0;
}

function normHistoryKey(s) {
  return String(s ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function parseHistoryDataset(aoa, headerRow, map, groupedMode) {
  if (!aoa || map.product == null) return { rows: [], rawCount: 0, customerCount: 0 };
  if (!groupedMode && map.customer == null) return { rows: [], rawCount: 0, customerCount: 0 };

  const dedup = new Map(); // `${custNorm}|${prodNorm}` -> { row, dateScore, isCreditNote }
  const customers = new Set();
  let rawCount = 0;
  let currentCustomer = "";

  for (let r = headerRow + 1; r < aoa.length; r++) {
    const row = aoa[r] || [];
    if (groupedMode) {
      const c0 = String(row[0] ?? "").trim();
      const restEmpty = row.slice(1).every((v) => String(v ?? "").trim() === "");
      if (c0 && restEmpty) {
        if (!/^(grand\s*total|sub\s*total|total|page\s+\d+)/i.test(c0)) {
          currentCustomer = c0;
        }
        continue;
      }
      // Skip repeated table header rows on multi-page exports.
      const prodHeaderCheck = String(row[map.product] ?? "").trim();
      if (/^product\s*name$/i.test(prodHeaderCheck) || /^item\s*name$/i.test(prodHeaderCheck)) continue;
    }

    const customer = groupedMode ? currentCustomer : String(row[map.customer] ?? "").trim();
    const product = String(row[map.product] ?? "").trim();
    if (!customer || !product) continue;
    if (isSummaryOrTotalLabel(product)) continue;

    const custNorm = normHistoryKey(customer);
    const prodNorm = normHistoryKey(product);
    if (!custNorm || !prodNorm) continue;

    rawCount++;
    customers.add(custNorm);

    const billRef = `${row[0] ?? ""} ${row[2] ?? ""}`.trim();
    const isCreditNote = groupedMode && /\bCN\s*[\/\-]/i.test(billRef);
    const rateNum = map.rate != null ? parseNumeric(row[map.rate]) : NaN;
    const rawDate = map.date != null ? row[map.date] : "";
    const billDate = parseHistoryIsoDate(rawDate);
    const dateScore = billDate ? Date.parse(`${billDate}T00:00:00Z`) : 0;
    const entry = {
      customer,
      product,
      uom: map.uom != null ? String(row[map.uom] ?? "").trim() : "",
      rate: Number.isNaN(rateNum) ? "" : rateNum,
      gst: map.gst != null ? normalizeGst(row[map.gst]) : "",
      mobile: map.mobile != null ? String(row[map.mobile] ?? "").trim() : "",
      email: map.email != null ? String(row[map.email] ?? "").trim() : "",
      billDate,
    };

    const key = `${custNorm}|${prodNorm}`;
    const prev = dedup.get(key);
    // Prefer regular invoice rows over Credit Notes (CN/...) so returns never overwrite invoice rates.
    const shouldReplace =
      !prev ||
      (prev.isCreditNote && !isCreditNote) ||
      (prev.isCreditNote === isCreditNote && dateScore >= prev.dateScore);

    if (shouldReplace) {
      dedup.set(key, {
        dateScore,
        isCreditNote,
        row: {
          ...entry,
          // Keep the earlier non-empty fields if the newer row left them blank.
          uom: entry.uom || prev?.row.uom || "",
          rate: entry.rate !== "" ? entry.rate : (prev?.row.rate ?? ""),
          gst: entry.gst !== "" ? entry.gst : (prev?.row.gst ?? ""),
          mobile: entry.mobile || prev?.row.mobile || "",
          email: entry.email || prev?.row.email || "",
          billDate: entry.billDate || prev?.row.billDate || "",
        },
      });
    } else if (prev && !prev.row.billDate && entry.billDate && !isCreditNote) {
      dedup.set(key, { ...prev, row: { ...prev.row, billDate: entry.billDate } });
    }
  }

  return {
    rows: [...dedup.values()].map((d) => d.row),
    rawCount,
    customerCount: customers.size,
  };
}

function PurchaseHistoryModal({ onClose, customers, loadingCustomers, dbError, onRefreshCustomers }) {
  const [tab, setTab] = useState("upload");
  const [histAoa, setHistAoa] = useState(null);
  const [histFileName, setHistFileName] = useState("");
  const [histHeaderRow, setHistHeaderRow] = useState(0);
  const [histCols, setHistCols] = useState([]);
  const [histMap, setHistMap] = useState({ customer: null, product: null, uom: null, rate: null, gst: null, date: null, mobile: null, email: null });
  const [groupedMode, setGroupedMode] = useState(false);
  const [importing, setImporting] = useState(false);
  const [importProgress, setImportProgress] = useState("");
  const [importMsg, setImportMsg] = useState(null); // { kind: "ok" | "err", text }
  const [expandedId, setExpandedId] = useState(null);
  const [expandedProducts, setExpandedProducts] = useState({});
  const [deletingId, setDeletingId] = useState(null);
  const inputRef = useRef(null);

  const handleHistoryFile = (file) => {
    setImportMsg(null);
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
        if (!rows || rows.length === 0) {
          setImportMsg({ kind: "err", text: "This file looks empty." });
          return;
        }
        const hRow = detectHistoryHeaderRow(rows);
        const mapping = autoMapHistory(rows, hRow);
        const isGrouped = detectGroupedPartywise(rows, hRow, mapping);
        setHistFileName(file.name);
        setHistAoa(rows);
        setHistHeaderRow(hRow);
        setHistCols(buildColumns(rows, hRow));
        setHistMap(mapping);
        setGroupedMode(isGrouped);
      } catch {
        setImportMsg({ kind: "err", text: "Couldn't read this file — use .xlsx, .xls, or .csv." });
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const parsedDataset = useMemo(
    () => parseHistoryDataset(histAoa, histHeaderRow, histMap, groupedMode),
    [histAoa, histHeaderRow, histMap, groupedMode]
  );
  const parsedPreview = parsedDataset.rows;

  const doImport = async () => {
    if (parsedPreview.length === 0) return;
    setImporting(true);
    setImportMsg(null);
    const BATCH = 500;
    let totalProducts = 0;
    let totalSkipped = 0;
    try {
      for (let i = 0; i < parsedPreview.length; i += BATCH) {
        const slice = parsedPreview.slice(i, i + BATCH);
        setImportProgress(
          parsedPreview.length > BATCH
            ? `Importing ${Math.min(i + slice.length, parsedPreview.length)} of ${parsedPreview.length}…`
            : "Importing to Neon…"
        );
        const resp = await fetch("/api/import-purchases", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ rows: slice }),
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data?.error || `Import failed (status ${resp.status}).`);
        totalProducts += Number(data.productsUpserted || 0);
        totalSkipped += Number(data.skipped || 0);
      }
      setImportMsg({
        kind: "ok",
        text: `Imported ${totalProducts} unique product${totalProducts === 1 ? "" : "s"} across ${parsedDataset.customerCount} customer${parsedDataset.customerCount === 1 ? "" : "s"}${totalSkipped ? ` (${totalSkipped} blank/invalid rows skipped)` : ""}.`,
      });
      await onRefreshCustomers();
    } catch (err) {
      setImportMsg({ kind: "err", text: err?.message || "Import failed." });
    } finally {
      setImporting(false);
      setImportProgress("");
    }
  };

  const toggleExpand = async (id) => {
    if (expandedId === id) {
      setExpandedId(null);
      return;
    }
    setExpandedId(id);
    if (expandedProducts[id]) return;
    try {
      const resp = await fetch(`/api/customers?id=${encodeURIComponent(id)}`);
      const data = await resp.json().catch(() => ({}));
      if (resp.ok && Array.isArray(data.products)) {
        setExpandedProducts((prev) => ({ ...prev, [id]: data.products }));
      }
    } catch {
      /* ignore transient fetch errors on expand */
    }
  };

  const handleDeleteCustomer = async (c) => {
    if (!window.confirm(`Remove "${c.name}" and all ${c.product_count} saved product(s) from purchase history?`)) return;
    setDeletingId(c.id);
    try {
      const resp = await fetch(`/api/customers?id=${encodeURIComponent(c.id)}`, { method: "DELETE" });
      if (!resp.ok) {
        const data = await resp.json().catch(() => ({}));
        setImportMsg({ kind: "err", text: data?.error || "Couldn't delete customer." });
        return;
      }
      if (expandedId === c.id) setExpandedId(null);
      setExpandedProducts((prev) => {
        const next = { ...prev };
        delete next[c.id];
        return next;
      });
      await onRefreshCustomers();
    } finally {
      setDeletingId(null);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4"
      style={{ backgroundColor: "rgba(21, 42, 69, 0.55)" }}
      onClick={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div
        className="w-full max-w-3xl rounded-lg shadow-xl overflow-hidden flex flex-col"
        style={{ backgroundColor: C.card, border: `1px solid ${C.border}`, maxHeight: "90vh" }}
      >
        <div className="px-6 py-4 flex items-center justify-between" style={{ borderBottom: `1px solid ${C.border}`, backgroundColor: C.paper }}>
          <div>
            <h2 className="text-lg" style={{ fontFamily: SERIF, color: C.inkDark }}>Customer Purchase History</h2>
            <p className="text-xs" style={{ color: C.muted }}>
              Stored in Neon Postgres — used to match uploaded items to each customer's previous product names.
            </p>
          </div>
          <button onClick={onClose} aria-label="Close purchase history" className="p-1 rounded" style={{ color: C.muted }}>
            <X size={20} />
          </button>
        </div>

        <div className="px-6 pt-3 flex gap-2" style={{ borderBottom: `1px solid ${C.border}` }}>
          {[
            { id: "upload", label: "Upload Excel / CSV" },
            { id: "customers", label: `Saved customers (${customers.length})` },
          ].map((t) => (
            <button
              key={t.id}
              onClick={() => { setTab(t.id); setImportMsg(null); }}
              className="px-3 py-2 text-sm"
              style={{
                fontWeight: tab === t.id ? 700 : 400,
                color: tab === t.id ? C.inkDark : C.muted,
                borderBottom: `2px solid ${tab === t.id ? C.gold : "transparent"}`,
                marginBottom: -1,
              }}
            >
              {t.label}
            </button>
          ))}
        </div>

        <div className="p-6 overflow-y-auto flex-1">
          {dbError && (
            <div className="mb-4 px-4 py-3 rounded flex items-start gap-2 text-sm" style={{ backgroundColor: C.dangerSoft, border: `1px solid ${C.danger}`, color: C.danger }}>
              <AlertTriangle size={16} style={{ marginTop: 2, flexShrink: 0 }} />
              <span>{dbError}</span>
            </div>
          )}

          {importMsg && (
            <div
              className="mb-4 px-4 py-3 rounded flex items-start gap-2 text-sm"
              style={{
                backgroundColor: importMsg.kind === "ok" ? C.goodSoft : C.dangerSoft,
                border: `1px solid ${importMsg.kind === "ok" ? C.good : C.danger}`,
                color: importMsg.kind === "ok" ? C.good : C.danger,
              }}
            >
              {importMsg.kind === "ok" ? <Check size={16} style={{ marginTop: 2, flexShrink: 0 }} /> : <AlertTriangle size={16} style={{ marginTop: 2, flexShrink: 0 }} />}
              <span>{importMsg.text}</span>
            </div>
          )}

          {tab === "upload" && (
            <div>
              <div
                className="rounded-lg p-6 text-center mb-4"
                style={{ backgroundColor: C.paper, border: `1px dashed ${C.border}` }}
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => {
                  e.preventDefault();
                  const f = e.dataTransfer.files && e.dataTransfer.files[0];
                  if (f) handleHistoryFile(f);
                }}
              >
                <p className="text-sm mb-3" style={{ color: C.muted }}>
                  Upload a <strong>Partywise/Itemwise Detail Report</strong> (like <em>PartywiseReport.XLS</em>) or a flat <strong>.xlsx / .xls / .csv</strong> with Customer &amp; Product columns.
                </p>
                <button
                  type="button"
                  onClick={() => inputRef.current && inputRef.current.click()}
                  className="px-4 py-2 rounded text-sm"
                  style={{ backgroundColor: C.ink, color: "#fff", fontWeight: 600 }}
                >
                  {histFileName ? `Change file (${histFileName})` : "Choose history file"}
                </button>
                <input
                  ref={inputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => handleHistoryFile(e.target.files[0])}
                />
              </div>

              {histAoa && (
                <div>
                  <div className="mb-3 px-3 py-2.5 rounded text-xs" style={{ backgroundColor: groupedMode ? C.goldSoft : C.paper, border: `1px solid ${groupedMode ? C.gold : C.border}` }}>
                    <label className="flex items-start gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        className="mt-0.5"
                        checked={groupedMode}
                        onChange={(e) => setGroupedMode(e.target.checked)}
                      />
                      <span>
                        <strong>Partywise grouped report</strong> — party/customer names appear alone in Column A above their item rows. Total rows and duplicate items are skipped automatically.
                      </span>
                    </label>
                  </div>

                  <Field label="Header row">
                    <select
                      value={histHeaderRow}
                      onChange={(e) => {
                        const newRow = parseInt(e.target.value, 10);
                        const mapping = autoMapHistory(histAoa, newRow);
                        setHistHeaderRow(newRow);
                        setHistCols(buildColumns(histAoa, newRow));
                        setHistMap(mapping);
                        setGroupedMode(detectGroupedPartywise(histAoa, newRow, mapping));
                      }}
                      className="w-full px-3 py-2 rounded text-sm"
                      style={selectStyle}
                    >
                      {Array.from({ length: Math.min(histAoa.length, 25) }, (_, r) => (
                        <option key={r} value={r}>
                          Row {r + 1}: {(histAoa[r] || []).filter(Boolean).slice(0, 5).join(" | ") || "(blank)"}
                        </option>
                      ))}
                    </select>
                  </Field>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-x-4">
                    {[
                      !groupedMode && { key: "customer", label: "Customer column *" },
                      { key: "product", label: "Product name column *" },
                      { key: "rate", label: "Rate column (optional)" },
                      { key: "date", label: "Bill Date column (optional — keeps latest rate)" },
                      { key: "uom", label: "UOM column (optional)" },
                      { key: "gst", label: "GST % column (optional)" },
                      !groupedMode && { key: "mobile", label: "Mobile column (optional)" },
                      !groupedMode && { key: "email", label: "Email column (optional)" },
                    ].filter(Boolean).map((f) => (
                      <Field key={f.key} label={f.label}>
                        <select
                          value={histMap[f.key] ?? ""}
                          onChange={(e) => setHistMap((m) => ({ ...m, [f.key]: e.target.value === "" ? null : parseInt(e.target.value, 10) }))}
                          className="w-full px-3 py-2 rounded text-sm"
                          style={selectStyle}
                        >
                          <option value="">{f.label.includes("*") ? "— select —" : "(none)"}</option>
                          {histCols.map((c) => (
                            <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                          ))}
                        </select>
                      </Field>
                    ))}
                  </div>

                  {parsedPreview.length > 0 && (
                    <div className="mt-2">
                      <div className="text-xs mb-2" style={{ color: C.muted }}>
                        Found <strong>{parsedDataset.customerCount}</strong> customer{parsedDataset.customerCount === 1 ? "" : "s"} and{" "}
                        <strong>{parsedPreview.length}</strong> unique product{parsedPreview.length === 1 ? "" : "s"}
                        {parsedDataset.rawCount > parsedPreview.length
                          ? ` (deduplicated from ${parsedDataset.rawCount} line items)`
                          : ""}{" "}
                        — showing first {Math.min(5, parsedPreview.length)}:
                      </div>
                      <div className="overflow-x-auto rounded mb-4" style={{ border: `1px solid ${C.border}` }}>
                        <table className="w-full text-xs" style={{ borderCollapse: "collapse" }}>
                          <thead>
                            <tr style={{ backgroundColor: C.paperDark }}>
                              <th className="px-2 py-1.5 text-left">Customer</th>
                              <th className="px-2 py-1.5 text-left">Product</th>
                              <th className="px-2 py-1.5 text-left">UOM</th>
                              <th className="px-2 py-1.5 text-left">Rate</th>
                              <th className="px-2 py-1.5 text-left">GST%</th>
                            </tr>
                          </thead>
                          <tbody>
                            {parsedPreview.slice(0, 5).map((p, idx) => (
                              <tr key={idx} style={{ borderTop: `1px solid ${C.border}` }}>
                                <td className="px-2 py-1.5">{p.customer}</td>
                                <td className="px-2 py-1.5">{p.product}</td>
                                <td className="px-2 py-1.5">{p.uom || "—"}</td>
                                <td className="px-2 py-1.5">{p.rate === "" ? "—" : p.rate}</td>
                                <td className="px-2 py-1.5">{p.gst === "" ? "—" : p.gst}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  <button
                    type="button"
                    onClick={doImport}
                    disabled={importing || parsedPreview.length === 0}
                    className="px-5 py-2 rounded text-sm"
                    style={{
                      backgroundColor: parsedPreview.length === 0 ? C.border : C.gold,
                      color: "#fff",
                      fontWeight: 600,
                      opacity: importing ? 0.7 : 1,
                    }}
                  >
                    {importing ? (importProgress || "Importing to Neon…") : `Import ${parsedPreview.length} unique item${parsedPreview.length === 1 ? "" : "s"} (${parsedDataset.customerCount} customers)`}
                  </button>
                </div>
              )}
            </div>
          )}

          {tab === "customers" && (
            <div>
              {loadingCustomers ? (
                <div className="text-sm py-6 text-center" style={{ color: C.muted }}>Loading customers…</div>
              ) : customers.length === 0 ? (
                <div className="text-sm py-6 text-center" style={{ color: C.muted }}>
                  No customers saved yet. Upload an Excel or CSV file in the first tab to seed purchase history.
                </div>
              ) : (
                <div className="flex flex-col gap-2">
                  {customers.map((c) => {
                    const isOpen = expandedId === c.id;
                    const prods = expandedProducts[c.id];
                    return (
                      <div key={c.id} className="rounded" style={{ border: `1px solid ${C.border}`, backgroundColor: C.paper }}>
                        <div className="px-3 py-2.5 flex items-center justify-between gap-2">
                          <button type="button" onClick={() => toggleExpand(c.id)} className="text-left flex-1">
                            <div className="text-sm" style={{ fontWeight: 600, color: C.inkDark }}>{c.name}</div>
                            <div className="text-xs" style={{ color: C.muted }}>
                              {c.product_count} saved product{c.product_count === 1 ? "" : "s"}
                              {c.mobile ? ` · ${c.mobile}` : ""}
                              {c.email ? ` · ${c.email}` : ""}
                            </div>
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteCustomer(c)}
                            disabled={deletingId === c.id}
                            title={`Delete ${c.name}`}
                            aria-label={`Delete ${c.name}`}
                            className="p-1.5 rounded"
                            style={{ color: C.danger, opacity: deletingId === c.id ? 0.5 : 1 }}
                          >
                            <Trash2 size={14} />
                          </button>
                        </div>
                        {isOpen && (
                          <div className="px-3 pb-3 pt-1" style={{ borderTop: `1px solid ${C.border}`, backgroundColor: C.card }}>
                            {!prods ? (
                              <div className="text-xs py-2" style={{ color: C.muted }}>Loading products…</div>
                            ) : prods.length === 0 ? (
                              <div className="text-xs py-2" style={{ color: C.muted }}>No products saved for this customer.</div>
                            ) : (
                              <ul className="text-xs flex flex-col gap-1 max-h-48 overflow-y-auto pt-1">
                                {prods.map((p) => (
                                  <li key={p.id} className="flex justify-between gap-2">
                                    <span style={{ color: C.text }}>{p.product_name}</span>
                                    <span style={{ color: C.muted }}>
                                      {[p.uom, p.last_rate != null ? `₹${p.last_rate}` : "", p.gst_percent != null ? `${p.gst_percent}% GST` : ""].filter(Boolean).join(" · ")}
                                    </span>
                                  </li>
                                ))}
                              </ul>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

export default function QuotationBuilder() {
  const [step, setStep] = useState(1);
  const [error, setError] = useState("");
  const [sourceName, setSourceName] = useState("");
  const [aoa, setAoa] = useState(null);
  const [headerRow, setHeaderRow] = useState(0);
  const [columns, setColumns] = useState([]);
  const [map, setMap] = useState({ slno: null, material: null, qty: null, uom: null, remarks: null, brand: null, rate: null, gst: null });
  const [combined, setCombined] = useState(false);
  const [appendRemarks, setAppendRemarks] = useState(true);
  const [repeatMode, setRepeatMode] = useState("overall"); // "overall" = every row as-is, "merge" = combine repeated items
  const [billToFound, setBillToFound] = useState(false); // true when the To block was auto-filled from an uploaded bill
  const [rawPdfItems, setRawPdfItems] = useState(null); // unmerged PDF/photo/AI-extracted items, so the mode can be switched back
  const [usedAiExtract, setUsedAiExtract] = useState(false); // true when Step 3 was reached via Extract with AI
  const [dragOverExcel, setDragOverExcel] = useState(false);
  const [dragOverPdf, setDragOverPdf] = useState(false);
  const [items, setItems] = useState([]);
  const [formInfo, setFormInfo] = useState({
    signatory: "rajesh",
    toCompany: "",
    toAddress: "",
    toName: "",
    toMobile: "",
    toEmail: "",
    date: new Date().toISOString().slice(0, 10),
    category: "",
    fileName: "Quotation.xlsx",
  });
  const fileInputRef = useRef(null);
  const pdfInputRef = useRef(null);
  const [pdfProcessing, setPdfProcessing] = useState(false);
  const [pdfProgress, setPdfProgress] = useState(null); // { done, total } pages while a PDF is being read
  const [aiSplitting, setAiSplitting] = useState(false);
  const [aiExtracting, setAiExtracting] = useState(false);

  // Previous customer purchase history (Neon Postgres + GEMINI_API_KEY_2 matching).
  const [showHistoryModal, setShowHistoryModal] = useState(false);
  const [historyCustomers, setHistoryCustomers] = useState([]);
  const [historyLoading, setHistoryLoading] = useState(false);
  const [historyError, setHistoryError] = useState("");
  const [selectedCustomerId, setSelectedCustomerId] = useState("");
  const [customerAutoDetected, setCustomerAutoDetected] = useState(false);
  const [autoDetectHint, setAutoDetectHint] = useState(null); // { status: "none" | "ambiguous" | "not_in_db", query, count }
  const [matchBusy, setMatchBusy] = useState(false);
  const [matchStatus, setMatchStatus] = useState(null); // { kind: "matched" | "not_found" | "no_matches" | "error", text }
  const [lastRevertedSnapshot, setLastRevertedSnapshot] = useState(null); // { items, matchStatus, count }
  const pendingAutoDetectRef = useRef(null);
  const autoDetectedKeysRef = useRef(new Set());
  const lastBillToRef = useRef(null);

  const loadHistoryCustomers = async () => {
    setHistoryLoading(true);
    setHistoryError("");
    try {
      const resp = await fetch("/api/customers");
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        setHistoryError(data?.error || `Couldn't load purchase history (status ${resp.status}).`);
        return;
      }
      setHistoryCustomers(Array.isArray(data.customers) ? data.customers : []);
    } catch {
      setHistoryError("Couldn't reach the purchase history service.");
    } finally {
      setHistoryLoading(false);
    }
  };

  // Preload saved customers on mount so auto-detection and the Step 3 search bar
  // are instant when a file is uploaded.
  useEffect(() => {
    loadHistoryCustomers();
  }, []);

  useEffect(() => {
    if (showHistoryModal) loadHistoryCustomers();
  }, [showHistoryModal]);

  const hasNumericRate = (v) =>
    v !== "" && v !== null && v !== undefined && Number.isFinite(Number(v));

  const revertAllMatchesList = (list) =>
    (list || []).map((it) => {
      if (!it.matchedFromHistory && !it.rateFromHistory && !it.rateConflict) return it;
      return {
        ...it,
        material: it.matchedFromHistory && it.originalMaterial ? it.originalMaterial : it.material,
        originalMaterial: null,
        matchedFromHistory: false,
        rate: it.rateFromHistory ? (it.originalRate ?? "") : it.rate,
        originalRate: undefined,
        historyRate: undefined,
        rateFromHistory: false,
        rateConflict: false,
        rateChoice: undefined,
        matchMethod: null,
      };
    });

  const runProductMatch = async ({
    customerId,
    customerName,
    mobile,
    email,
    targetItems,
    silentIfUnconfigured = false,
    autoDetected = false,
    forceSetCompany = false,
  }) => {
    const list = targetItems || items;
    if (!list || list.length === 0) return;
    if (!customerId && !customerName && !mobile && !email) {
      setMatchStatus({ kind: "error", text: "Search and select a saved customer first to match against previous purchases." });
      return;
    }
    setMatchBusy(true);
    setMatchStatus(null);
    setLastRevertedSnapshot(null);
    try {
      const resp = await fetch("/api/match-products", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          customerId: customerId || undefined,
          customerName: customerName || undefined,
          mobile: mobile || undefined,
          email: email || undefined,
          items: list.map((it) => ({ material: it.material })),
        }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        const msg = data?.error || `Matching failed (status ${resp.status}).`;
        if (silentIfUnconfigured && /DATABASE_URL|GEMINI_API_KEY_2/i.test(msg)) return;
        setMatchStatus({ kind: "error", text: msg });
        return;
      }
      if (!data.found) {
        setCustomerAutoDetected(false);
        setAutoDetectHint({ status: "not_in_db", query: customerName || "", count: 0 });
        setMatchStatus({
          kind: "not_found",
          text: customerName
            ? `No previous purchases found for "${customerName}" — keeping uploaded product names as-is. You can still search for a company below.`
            : "No previous purchases found for this customer — keeping uploaded product names as-is.",
        });
        return;
      }
      if (data.customer) {
        setSelectedCustomerId(String(data.customer.id));
        setCustomerAutoDetected(autoDetected);
        setAutoDetectHint(null);
        setFormInfo((f) => ({
          ...f,
          toCompany: forceSetCompany ? (data.customer.name || f.toCompany) : (f.toCompany || data.customer.name || ""),
          toMobile: f.toMobile || data.customer.mobile || "",
          toEmail: f.toEmail || data.customer.email || "",
        }));
      }
      const matches = Array.isArray(data.matches) ? data.matches : [];
      if (matches.length === 0) {
        setMatchStatus({
          kind: "no_matches",
          text: `Selected "${data.customer?.name}" (${data.customer?.productCount ?? 0} saved items), but none of the uploaded items matched — keeping uploaded names as-is.`,
        });
        return;
      }
      const matchByIdx = new Map(matches.map((m) => [m.index, m]));
      let nameChanges = 0;
      let autoAppliedRates = 0;
      let conflictRates = 0;
      for (const m of matches) {
        const it = list[m.index];
        if (!it) continue;
        if (m.matched && m.matched !== m.original) nameChanges++;
        if (hasNumericRate(m.rate)) {
          const dbRate = Number(m.rate);
          const upRaw = it.rateFromHistory || it.rateConflict ? it.originalRate : it.rate;
          if (!hasNumericRate(upRaw)) {
            autoAppliedRates++;
          } else if (Math.abs(Number(upRaw) - dbRate) >= 0.005) {
            conflictRates++;
          }
        }
      }
      setItems((prev) =>
        prev.map((it, idx) => {
          const m = matchByIdx.get(idx);
          if (!m) return it;
          const hasNameChange = Boolean(m.matched && m.matched !== m.original);
          const hasDbRate = hasNumericRate(m.rate);
          const dbRate = hasDbRate ? Number(m.rate) : null;
          const baseUploadedRate = it.rateFromHistory || it.rateConflict ? it.originalRate : it.rate;
          const hasUploadedRate = hasNumericRate(baseUploadedRate);
          const isRateConflict = hasDbRate && hasUploadedRate && Math.abs(Number(baseUploadedRate) - dbRate) >= 0.005;
          const autoApplyRate = hasDbRate && !hasUploadedRate;
          if (!hasNameChange && !autoApplyRate && !isRateConflict) return it;
          return {
            ...it,
            material: hasNameChange ? m.matched : it.material,
            originalMaterial: hasNameChange ? (it.originalMaterial || m.original) : it.originalMaterial,
            matchedFromHistory: hasNameChange ? true : it.matchedFromHistory,
            rate: autoApplyRate ? dbRate : it.rate,
            originalRate: autoApplyRate
              ? (it.rateFromHistory || it.rateConflict ? it.originalRate : "")
              : isRateConflict
                ? Number(baseUploadedRate)
                : it.originalRate,
            historyRate: isRateConflict ? dbRate : it.historyRate,
            rateFromHistory: autoApplyRate ? true : isRateConflict ? false : it.rateFromHistory,
            rateConflict: isRateConflict ? true : it.rateConflict,
            rateChoice: isRateConflict ? "uploaded" : it.rateChoice,
            matchMethod: m.method || "ai",
          };
        })
      );
      if (nameChanges === 0 && autoAppliedRates === 0 && conflictRates === 0) {
        setMatchStatus({
          kind: "no_matches",
          text: `Selected "${data.customer?.name}" (${data.customer?.productCount ?? 0} saved items), but no new names or prices to apply.`,
        });
        return;
      }
      const parts = [];
      if (nameChanges > 0) parts.push(`${nameChanges} product name${nameChanges === 1 ? "" : "s"}`);
      if (autoAppliedRates > 0) parts.push(`${autoAppliedRates} price${autoAppliedRates === 1 ? "" : "s"}`);
      const conflictNote =
        conflictRates > 0
          ? ` ${conflictRates} item${conflictRates === 1 ? " has" : "s have"} a different uploaded rate — choose which rate to use below.`
          : "";
      setMatchStatus({
        kind: "matched",
        text:
          parts.length > 0
            ? `${autoDetected ? "Auto-detected " : ""}"${data.customer?.name}" — applied ${parts.join(" and ")} from previous purchases (of ${list.length} item${list.length === 1 ? "" : "s"}).${conflictNote}`
            : `${autoDetected ? "Auto-detected " : ""}"${data.customer?.name}" — matched previous purchases.${conflictNote}`,
      });
    } catch (err) {
      if (!silentIfUnconfigured) {
        setMatchStatus({ kind: "error", text: err?.message || "Couldn't reach the AI matching service." });
      }
    } finally {
      setMatchBusy(false);
    }
  };

  // Triggers customer auto-detection once per uploaded file/sheet when entering Step 3.
  // If historyCustomers is still loading, parks the request in pendingAutoDetectRef and
  // the effect below executes it automatically as soon as the list arrives.
  const queueAutoDetectCustomer = ({ key, billTo, aoaRows, hRow, srcName, shName, targetItems }) => {
    if (!key || autoDetectedKeysRef.current.has(key)) return;
    pendingAutoDetectRef.current = {
      key,
      billTo: billTo || null,
      aoa: aoaRows || null,
      headerRow: hRow ?? 0,
      sourceName: srcName || "",
      sheetName: shName || "",
      targetItems: targetItems || [],
    };
    setAutoDetectHint(null);
    if (!historyLoading && historyCustomers.length > 0) {
      runPendingAutoDetect();
    } else if (!historyLoading && historyError && billTo && (billTo.company || billTo.mobile || billTo.email)) {
      // Fallback to server-side exact match if /api/customers couldn't load.
      autoDetectedKeysRef.current.add(key);
      pendingAutoDetectRef.current = null;
      runProductMatch({
        customerName: billTo.company,
        mobile: billTo.mobile,
        email: billTo.email,
        targetItems,
        silentIfUnconfigured: true,
        autoDetected: true,
      });
    }
  };

  const runPendingAutoDetect = () => {
    const req = pendingAutoDetectRef.current;
    if (!req || autoDetectedKeysRef.current.has(req.key)) return;
    autoDetectedKeysRef.current.add(req.key);
    pendingAutoDetectRef.current = null;

    const result = matchCustomerFromClues({
      billTo: req.billTo,
      aoa: req.aoa,
      headerRow: req.headerRow,
      sourceName: req.sourceName,
      sheetName: req.sheetName,
      customers: historyCustomers,
    });

    if (result.status === "matched" && result.customer) {
      setSelectedCustomerId(String(result.customer.id));
      setCustomerAutoDetected(true);
      setAutoDetectHint(null);
      runProductMatch({
        customerId: result.customer.id,
        customerName: result.customer.name,
        targetItems: req.targetItems,
        silentIfUnconfigured: true,
        autoDetected: true,
      });
    } else if (result.status === "ambiguous") {
      setSelectedCustomerId("");
      setCustomerAutoDetected(false);
      setAutoDetectHint({ status: "ambiguous", query: result.query, count: result.matches.length });
    } else if (result.status === "not_in_db") {
      setSelectedCustomerId("");
      setCustomerAutoDetected(false);
      setAutoDetectHint({ status: "not_in_db", query: result.query, count: 0 });
      setMatchStatus({
        kind: "not_found",
        text: `No previous purchases found for "${result.query}" — keeping uploaded product names as-is. You can search for another company below.`,
      });
    } else {
      setSelectedCustomerId("");
      setCustomerAutoDetected(false);
      setAutoDetectHint({ status: "none", query: "", count: 0 });
    }
  };

  useEffect(() => {
    if (step === 3 && !historyLoading && pendingAutoDetectRef.current) {
      if (historyCustomers.length > 0) {
        runPendingAutoDetect();
      } else if (historyError && pendingAutoDetectRef.current.billTo) {
        const req = pendingAutoDetectRef.current;
        autoDetectedKeysRef.current.add(req.key);
        pendingAutoDetectRef.current = null;
        runProductMatch({
          customerName: req.billTo.company,
          mobile: req.billTo.mobile,
          email: req.billTo.email,
          targetItems: req.targetItems,
          silentIfUnconfigured: true,
          autoDetected: true,
        });
      }
    }
  }, [step, historyLoading, historyCustomers, historyError]);

  const handleSelectCustomer = (customer) => {
    const cleanItems = revertAllMatchesList(items);
    setItems(cleanItems);
    setSelectedCustomerId(String(customer.id));
    setCustomerAutoDetected(false);
    setAutoDetectHint(null);
    setFormInfo((f) => ({
      ...f,
      toCompany: customer.name || f.toCompany,
      toMobile: f.toMobile || customer.mobile || "",
      toEmail: f.toEmail || customer.email || "",
    }));
    if (cleanItems.length > 0) {
      runProductMatch({
        customerId: customer.id,
        customerName: customer.name,
        targetItems: cleanItems,
        autoDetected: false,
        forceSetCompany: true,
      });
    }
  };

  const handleClearCustomer = () => {
    setSelectedCustomerId("");
    setCustomerAutoDetected(false);
    setAutoDetectHint({ status: "none", query: "", count: 0 });
    setMatchStatus(null);
    setLastRevertedSnapshot(null);
  };

  const handleRevertAllMatches = () => {
    const revertedCount = items.filter((it) => it.matchedFromHistory || it.rateFromHistory || it.rateConflict).length;
    setLastRevertedSnapshot({
      items,
      matchStatus,
      count: revertedCount,
    });
    setItems((prev) => revertAllMatchesList(prev));
    setMatchStatus({ kind: "no_matches", text: "Reverted all matched names and prices back to the original uploaded values." });
  };

  const handleUndoRevertAll = () => {
    if (!lastRevertedSnapshot) return;
    setItems(lastRevertedSnapshot.items);
    setMatchStatus(lastRevertedSnapshot.matchStatus);
    setLastRevertedSnapshot(null);
  };

  // Multi-sheet workflow: every sheet in the source workbook is mapped and reviewed
  // one at a time (reusing the same step-2/step-3 UI), and its finished item list is
  // pushed onto sheetResults. Once every sheet has been through step 3, step 4 runs
  // once (shared quotation details) and generate() builds one workbook with one
  // quotation tab per sheet.
  const [sheetQueue, setSheetQueue] = useState([]); // [{ name, rows }]
  const [sheetIndex, setSheetIndex] = useState(0);
  const [sheetResults, setSheetResults] = useState([]); // [{ name, items }]

  const recompute = (data, hRow, mapping, combinedFlag) => {
    const built = buildItems(data, hRow, mapping, combinedFlag, appendRemarks, repeatMode);
    setItems(built);
  };

  // Loads one sheet's rows into the step-2/step-3 working state (header row, column
  // mapping, combined-cell detection, parsed items) — used both for the first sheet
  // right after upload and for advancing to the next sheet in the queue.
  const loadSheetForMapping = (sheetEntry) => {
    const rows = sheetEntry.rows;
    const hRow = detectHeaderRow(rows);
    const cols = buildColumns(rows, hRow);
    const autoMapping = autoMap(rows, hRow);
    const isCombined = detectCombined(rows, hRow, autoMapping);
    setAoa(rows);
    setHeaderRow(hRow);
    setColumns(cols);
    setMap(autoMapping);
    setCombined(isCombined);
    const built = buildItems(rows, hRow, autoMapping, isCombined, appendRemarks, repeatMode);
    setItems(built);
  };

  const handleFiles = async (fileList) => {
    setError("");
    const files = Array.from(fileList || []).filter(Boolean);
    if (files.length === 0) return;

    const allSheets = [];
    for (const file of files) {
      if (!/\.xlsx?$/i.test(file.name)) {
        setError(`"${file.name}" isn't an Excel file. Please choose .xlsx or .xls files.`);
        return;
      }
      try {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
        const nonEmpty = wb.SheetNames.map((sheetName) => {
          const ws = wb.Sheets[sheetName];
          const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
          return { sheetName, rows };
        }).filter((s) => s.rows && s.rows.length > 0);

        const baseName = file.name.replace(/\.[^/.]+$/, "");
        for (const s of nonEmpty) {
          const label =
            files.length === 1
              ? s.sheetName
              : nonEmpty.length === 1
                ? baseName
                : `${baseName} - ${s.sheetName}`;
          allSheets.push({ name: label, rows: s.rows, fileName: file.name });
        }
      } catch {
        setError(`Couldn't read "${file.name}" — please make sure it's a valid .xlsx or .xls spreadsheet.`);
        return;
      }
    }

    if (allSheets.length === 0) {
      setError(files.length === 1 ? "This file looks empty. Please try a different file." : "These files look empty. Please try different files.");
      return;
    }

    const displaySource = files.length === 1 ? files[0].name : `${files[0].name} + ${files.length - 1} more`;
    setSourceName(displaySource);
    setSheetQueue(allSheets);
    setSheetIndex(0);
    setSheetResults([]);
    setSelectedCustomerId("");
    setCustomerAutoDetected(false);
    setAutoDetectHint(null);
    setMatchStatus(null);
    setLastRevertedSnapshot(null);
    lastBillToRef.current = null;
    autoDetectedKeysRef.current = new Set();
    pendingAutoDetectRef.current = null;
    loadSheetForMapping(allSheets[0]);
    setStep(2);
  };

  const IMAGE_TYPES = ["image/jpeg", "image/jpg", "image/png", "image/webp"];

  const handlePdfFiles = async (fileList) => {
    setError("");
    const files = Array.from(fileList || []).filter(Boolean);
    if (files.length === 0) return;

    const classified = [];
    for (const file of files) {
      const isImage = IMAGE_TYPES.includes(file.type) || /\.(jpe?g|png|webp)$/i.test(file.name);
      const isPdf = file.type === "application/pdf" || /\.pdf$/i.test(file.name);
      if (!isImage && !isPdf) {
        setError(`"${file.name}" isn't supported here. Please choose PDF, JPG, PNG, or WEBP files.`);
        return;
      }
      classified.push({ file, isImage, isPdf });
    }

    setPdfProcessing(true);
    setPdfProgress(null);

    try {
      // Pre-open PDFs and convert images so we can report accurate total page progress across all files.
      const pdfEntries = [];
      const imageEntries = [];
      let totalPages = 0;

      for (const entry of classified) {
        if (entry.isImage) {
          const img = await imageFileToPageImage(entry.file).catch(() => {
            throw new Error(`Couldn't read image "${entry.file.name}".`);
          });
          imageEntries.push({ file: entry.file, img });
          totalPages += 1;
        } else {
          const buf = await entry.file.arrayBuffer();
          const pdf = await openPdf(buf);
          if (pdf.numPages === 0) {
            throw new Error(`"${entry.file.name}" looks empty.`);
          }
          pdfEntries.push({ file: entry.file, pdf });
          totalPages += pdf.numPages;
        }
      }

      if (totalPages === 0) {
        setError("These files look empty. Please try different files.");
        return;
      }

      setPdfProgress({ done: 0, total: totalPages });
      let completedPages = 0;
      const combinedItems = [];
      let firstBillTo = null;

      // Read all PDF documents (each in page order, parallel batches inside extractItemsFromPdfDocument).
      for (const pe of pdfEntries) {
        const res = await extractItemsFromPdfDocument(pe.pdf, (done) => {
          setPdfProgress({ done: completedPages + done, total: totalPages });
        });
        completedPages += pe.pdf.numPages;
        combinedItems.push(...res.items);
        if (!firstBillTo && res.billTo) firstBillTo = res.billTo;
      }

      // Read all uploaded images in batches of PDF_BATCH_PAGES (with parallel workers).
      if (imageEntries.length > 0) {
        const imgBatches = [];
        for (let i = 0; i < imageEntries.length; i += PDF_BATCH_PAGES) {
          imgBatches.push(imageEntries.slice(i, i + PDF_BATCH_PAGES));
        }
        const imgResults = new Array(imgBatches.length);
        let nextIdx = 0;
        let failure = null;

        const worker = async () => {
          while (!failure) {
            const idx = nextIdx++;
            if (idx >= imgBatches.length) return;
            const batch = imgBatches[idx];
            try {
              imgResults[idx] = await extractBatchWithSplit(batch.map((b) => b.img));
              completedPages += batch.length;
              setPdfProgress({ done: completedPages, total: totalPages });
            } catch (err) {
              failure = failure || new Error(`${err?.message || "Unknown error"} (while reading "${batch[0].file.name}")`);
              return;
            }
          }
        };
        await Promise.all(Array.from({ length: Math.min(PDF_CONCURRENCY, imgBatches.length) }, worker));
        if (failure) throw failure;
        for (const r of imgResults) {
          combinedItems.push(...r.items);
          if (!firstBillTo && r.billTo) firstBillTo = r.billTo;
        }
      }

      if (combinedItems.length === 0) {
        setError(
          files.length === 1
            ? "Couldn't find any items in this file. Please check the file or try the Excel upload instead."
            : "Couldn't find any items in these files. Please check the files or try the Excel upload instead."
        );
        return;
      }

      const displaySource = files.length === 1 ? files[0].name : `${files[0].name} + ${files.length - 1} more`;
      setSourceName(displaySource);
      if (firstBillTo) {
        setFormInfo((f) => ({
          ...f,
          toCompany: firstBillTo.company || f.toCompany,
          toAddress: firstBillTo.address || f.toAddress,
          toName: firstBillTo.name || f.toName,
          toMobile: firstBillTo.mobile || f.toMobile,
          toEmail: firstBillTo.email || f.toEmail,
        }));
      }
      setBillToFound(!!firstBillTo);
      setAoa(null);
      setRawPdfItems(combinedItems);
      const displayItems = repeatMode === "merge" ? mergeDuplicateItems(combinedItems) : combinedItems;
      setItems(displayItems);
      setSheetQueue([{ name: displaySource, rows: null }]);
      setSheetIndex(0);
      setSheetResults([]);
      setSelectedCustomerId("");
      setCustomerAutoDetected(false);
      setAutoDetectHint(null);
      setMatchStatus(null);
      setLastRevertedSnapshot(null);
      lastBillToRef.current = firstBillTo || null;
      autoDetectedKeysRef.current = new Set();
      setStep(3);
      queueAutoDetectCustomer({
        key: `pdf:${files.map((f) => f.name).join("|")}`,
        billTo: firstBillTo || null,
        aoaRows: null,
        hRow: 0,
        srcName: files[0].name,
        shName: "",
        targetItems: displayItems,
      });
    } catch (err) {
      const detail = err?.message ? ` (${err.message})` : "";
      setError(
        `Couldn't extract items automatically${detail}. Please try again or use the Excel upload instead.`
      );
    } finally {
      setPdfProcessing(false);
      setPdfProgress(null);
    }
  };

  const onHeaderRowChange = (newRow) => {
    if (!aoa) return;
    const cols = buildColumns(aoa, newRow);
    const autoMapping = autoMap(aoa, newRow);
    const isCombined = detectCombined(aoa, newRow, autoMapping);
    setHeaderRow(newRow);
    setColumns(cols);
    setMap(autoMapping);
    setCombined(isCombined);
    recompute(aoa, newRow, autoMapping, isCombined);
  };

  const onMapChange = (field, value) => {
    const v = value === "" ? null : parseInt(value, 10);
    const newMap = { ...map, [field]: v };
    setMap(newMap);
    recompute(aoa, headerRow, newMap, combined);
  };

  const onCombinedToggle = (checked) => {
    setCombined(checked);
    recompute(aoa, headerRow, map, checked);
  };

  const onRepeatModeChange = (mode) => {
    setRepeatMode(mode);
    if (usedAiExtract && rawPdfItems) {
      setItems(mode === "merge" ? mergeDuplicateItems(rawPdfItems) : rawPdfItems);
    } else if (aoa) {
      setItems(buildItems(aoa, headerRow, map, combined, appendRemarks, mode));
    } else if (rawPdfItems) {
      setItems(mode === "merge" ? mergeDuplicateItems(rawPdfItems) : rawPdfItems);
    }
  };

  const onAppendRemarksToggle = (checked) => {
    setAppendRemarks(checked);
    const built = buildItems(aoa, headerRow, map, combined, checked, repeatMode);
    setItems(built);
  };

  // "Split with AI" — sends the current sheet's raw rows to Claude as plain text,
  // has it untangle item/qty/unit out of the messy cells, appends the result as
  // three new columns onto this sheet's working data, and auto-maps
  // material/qty/uom onto those columns. Stays on Step 2 so the user can confirm
  // (or further adjust) the mapping before moving on — mirrors what a person would
  // do by hand, just done for them. Only touches this sheet's working state, so it
  // never disturbs other sheets already banked in sheetResults.
  const splitWithAI = async () => {
    if (!aoa) return;
    setError("");
    setAiSplitting(true);
    try {
      const parsed = await extractSheetWithAI(aoa, headerRow);
      if (parsed.length === 0) {
        setError("The AI couldn't split any rows into item, quantity and unit on this sheet. Please map the columns manually instead.");
        return;
      }
      const parsedByRowIndex = new Map(parsed.map((p) => [p.rowIndex, p]));
      const { rows: nextRows, itemCol, qtyCol, uomCol } = appendAiSplitColumns(aoa, headerRow, parsedByRowIndex);
      const cols = buildColumns(nextRows, headerRow);
      const newMap = { ...map, material: itemCol, qty: qtyCol, uom: uomCol };
      setAoa(nextRows);
      setColumns(cols);
      setMap(newMap);
      setCombined(false);
      recompute(nextRows, headerRow, newMap, false);
      // Keep this sheet's entry in the queue in sync with the AI-split columns, in
      // case the user revisits it, without touching any other sheet's rows.
      setSheetQueue((prev) => {
        const next = [...prev];
        if (next[sheetIndex]) next[sheetIndex] = { ...next[sheetIndex], rows: nextRows };
        return next;
      });
    } catch (err) {
      const detail = err?.message ? ` (${err.message})` : "";
      setError(`Couldn't split this sheet with AI${detail}. Please try again or map columns manually.`);
    } finally {
      setAiSplitting(false);
    }
  };

  // "Extract with AI" — same call as splitWithAI, but skips mapping entirely and
  // drops the finished item list straight onto Step 3, the same landing point the
  // PDF/photo upload path uses. Doesn't touch aoa/columns/map for this sheet, so
  // the mapping UI is left exactly as it was if the user comes back to Step 2.
  const extractWithAI = async () => {
    if (!aoa) return;
    setError("");
    setAiExtracting(true);
    try {
      const parsed = await extractSheetWithAI(aoa, headerRow);
      const built = parsed
        .map((p) => ({ material: p.material, qty: p.qty, uom: p.uom, rate: p.rate ?? "", gst: p.gst ?? "", flagged: p.flagged }))
        .filter((it) => it.material !== "");
      if (built.length === 0) {
        setError("The AI couldn't find any items on this sheet. Please map the columns manually instead.");
        return;
      }
      setRawPdfItems(built);
      setUsedAiExtract(true);
      const displayItems = repeatMode === "merge" ? mergeDuplicateItems(built) : built;
      setItems(displayItems);
      setStep(3);
      queueAutoDetectCustomer({
        key: `excel:${sourceName}:${sheetIndex}:${currentSheetName}`,
        billTo: lastBillToRef.current,
        aoaRows: aoa,
        hRow: headerRow,
        srcName: sheetQueue[sheetIndex]?.fileName || sourceName,
        shName: currentSheetName,
        targetItems: displayItems,
      });
    } catch (err) {
      const detail = err?.message ? ` (${err.message})` : "";
      setError(`Couldn't extract items from this sheet with AI${detail}. Please try again or map columns manually.`);
    } finally {
      setAiExtracting(false);
    }
  };

  const applyRateChoiceAll = (choice) => {
    setItems((prev) =>
      prev.map((it) => {
        if (!it.rateConflict) return it;
        if (choice === "previous") {
          return { ...it, rate: it.historyRate, rateFromHistory: true, rateChoice: "previous" };
        }
        return { ...it, rate: it.originalRate, rateFromHistory: false, rateChoice: "uploaded" };
      })
    );
  };

  const toggleRowRateChoice = (i) => {
    setItems((prev) => {
      const next = [...prev];
      const cur = next[i];
      if (!cur || !cur.rateConflict) return prev;
      if (cur.rateChoice === "previous") {
        next[i] = { ...cur, rate: cur.originalRate, rateFromHistory: false, rateChoice: "uploaded" };
      } else {
        next[i] = { ...cur, rate: cur.historyRate, rateFromHistory: true, rateChoice: "previous" };
      }
      return next;
    });
  };

  const updateItem = (i, field, value) => {
    setItems((prev) => {
      const next = [...prev];
      const cur = next[i];
      if (field === "material" && cur.matchedFromHistory && value === cur.originalMaterial) {
        next[i] = { ...cur, material: value, originalMaterial: null, matchedFromHistory: false, matchMethod: null };
      } else if (field === "rate" && (cur.rateFromHistory || cur.rateConflict)) {
        next[i] = {
          ...cur,
          rate: value,
          originalRate: undefined,
          historyRate: undefined,
          rateFromHistory: false,
          rateConflict: false,
          rateChoice: undefined,
        };
      } else {
        next[i] = { ...cur, [field]: value, flagged: field === "qty" ? false : cur.flagged };
      }
      return next;
    });
  };

  const revertItemMatch = (i) => {
    setItems((prev) => {
      const next = [...prev];
      const cur = next[i];
      if (!cur || !cur.originalMaterial) return prev;
      next[i] = {
        ...cur,
        material: cur.originalMaterial,
        originalMaterial: null,
        matchedFromHistory: false,
        rate: cur.rateFromHistory ? (cur.originalRate ?? "") : cur.rate,
        originalRate: undefined,
        historyRate: undefined,
        rateFromHistory: false,
        rateConflict: false,
        rateChoice: undefined,
        matchMethod: null,
      };
      return next;
    });
  };

  const revertItemRate = (i) => {
    setItems((prev) => {
      const next = [...prev];
      const cur = next[i];
      if (!cur || !cur.rateFromHistory) return prev;
      if (cur.rateConflict) {
        next[i] = { ...cur, rate: cur.originalRate, rateFromHistory: false, rateChoice: "uploaded" };
      } else {
        next[i] = { ...cur, rate: cur.originalRate ?? "", originalRate: undefined, rateFromHistory: false };
      }
      return next;
    });
  };

  const removeItem = (i) => setItems((prev) => prev.filter((_, idx) => idx !== i));
  const addItem = () => setItems((prev) => [...prev, { material: "", qty: "", uom: "", rate: "", gst: "", flagged: false }]);

  const flaggedCount = items.filter((it) => it.flagged).length;
  const isMultiSheet = sheetQueue.length > 1;
  const currentSheetName = sheetQueue[sheetIndex]?.name || sourceName;
  // Ambiguous mapping on the current sheet: qty/unit look combined in one cell, or
  // material/qty couldn't be auto-mapped to a column at all. Drives the AI-assist
  // banner on Step 2.
  const mappingAmbiguous = !!aoa && (combined || map.material == null || map.qty == null);
  const aiBusy = aiSplitting || aiExtracting;

  // Called from "Continue" on step 3. If more sheets remain in the queue, banks this
  // sheet's items and loops back to step 2 for the next sheet instead of moving on to
  // step 4 — step 4 (quote details) only runs once, after every sheet is done.
  const finishSheetOrContinue = () => {
    const updatedResults = [...sheetResults];
    updatedResults[sheetIndex] = { name: currentSheetName, items };
    const isLastSheet = sheetIndex + 1 >= sheetQueue.length;

    if (!isLastSheet) {
      const nextIndex = sheetIndex + 1;
      setSheetResults(updatedResults);
      setSheetIndex(nextIndex);
      setUsedAiExtract(false);
      setRawPdfItems(null);
      setMatchStatus(null);
      setLastRevertedSnapshot(null);
      loadSheetForMapping(sheetQueue[nextIndex]);
      setStep(2);
      return;
    }

    setSheetResults(updatedResults);
    const guessCategory = sourceName.replace(/\.[^/.]+$/, "").replace(/[_\-]+/g, " ").trim();
    setFormInfo((f) => ({
      ...f,
      category: f.category || guessCategory,
      fileName: `Quotation - ${guessCategory || "Items"}.xlsx`,
    }));
    setStep(4);
  };

  const [generating, setGenerating] = useState(false);

  const generate = async () => {
    setError("");
    setGenerating(true);
    try {
      const buffer = await buildMultiWorkbookAsync(sheetResults, formInfo);
      const name = formInfo.fileName.trim() || "Quotation.xlsx";
      downloadArrayBuffer(buffer, name.endsWith(".xlsx") ? name : `${name}.xlsx`);
      setStep(5);
    } catch (err) {
      setError("Something went wrong generating the file. Please try again.");
    } finally {
      setGenerating(false);
    }
  };

  const startOver = () => {
    setStep(1);
    setError("");
    setSourceName("");
    setAoa(null);
    setHeaderRow(0);
    setColumns([]);
    setMap({ slno: null, material: null, qty: null, uom: null, remarks: null, brand: null, rate: null, gst: null });
    setCombined(false);
    setAppendRemarks(true);
    setRepeatMode("overall");
    setRawPdfItems(null);
    setUsedAiExtract(false);
    setSelectedCustomerId("");
    setCustomerAutoDetected(false);
    setAutoDetectHint(null);
    setMatchStatus(null);
    setLastRevertedSnapshot(null);
    lastBillToRef.current = null;
    autoDetectedKeysRef.current = new Set();
    pendingAutoDetectRef.current = null;
    setDragOverExcel(false);
    setDragOverPdf(false);
    setBillToFound(false);
    setItems([]);
    setSheetQueue([]);
    setSheetIndex(0);
    setSheetResults([]);
    setFormInfo({
      signatory: "rajesh",
      toCompany: "",
      toAddress: "",
      toName: "",
      toMobile: "",
      toEmail: "",
      date: new Date().toISOString().slice(0, 10),
      category: "",
      fileName: "Quotation.xlsx",
    });
    if (fileInputRef.current) fileInputRef.current.value = "";
    if (pdfInputRef.current) pdfInputRef.current.value = "";
  };

  const rowCountOptions = useMemo(() => {
    if (!aoa) return [];
    const n = Math.min(aoa.length, 25);
    return Array.from({ length: n }, (_, i) => i);
  }, [aoa]);

  const steps = ["Upload", "Map columns", "Review items", "Quote details", "Download"];

  return (
    <div className="min-h-screen w-full" style={{ backgroundColor: C.paper, color: C.text }}>
      <div className="max-w-4xl mx-auto px-6 py-10">
        <header className="mb-8 flex items-start justify-between gap-4 flex-wrap">
          <div className="flex-1 min-w-0">
            <div className="text-xs tracking-wide mb-1" style={{ color: C.gold, fontWeight: 700 }}>
              OFFICEBAZZAR
            </div>
            <h1 className="text-3xl mb-1" style={{ fontFamily: SERIF, color: C.inkDark }}>
              Quotation Builder
            </h1>
            <p className="text-sm" style={{ color: C.muted }}>
              Drop in any supplier list — the layout, header text, or column order don't matter.
              It always comes out in your exact quotation format: same colors, fonts and borders,
              only the data changes.
            </p>
          </div>
          <button
            type="button"
            onClick={() => setShowHistoryModal(true)}
            className="px-3.5 py-2 rounded text-sm flex items-center gap-2 shrink-0"
            style={{ backgroundColor: C.card, color: C.ink, border: `1px solid ${C.border}`, fontWeight: 600 }}
          >
            <History size={15} /> Purchase History
          </button>
        </header>

        {/* step indicator */}
        <div className="flex items-center gap-2 mb-8 flex-wrap">
          {steps.map((label, i) => (
            <React.Fragment key={label}>
              <div className="flex items-center gap-2">
                <StepDot n={i + 1} active={step === i + 1} done={step > i + 1} />
                <span className="text-sm" style={{ color: step === i + 1 ? C.inkDark : C.muted, fontWeight: step === i + 1 ? 700 : 400 }}>
                  {label}
                </span>
              </div>
              {i < steps.length - 1 && <div className="w-6 h-px" style={{ backgroundColor: C.border }} />}
            </React.Fragment>
          ))}
        </div>

        {error && (
          <div className="mb-6 px-4 py-3 rounded flex items-start gap-2" style={{ backgroundColor: C.dangerSoft, border: `1px solid ${C.danger}` }}>
            <AlertTriangle size={18} style={{ color: C.danger, marginTop: 2 }} />
            <div className="text-sm" style={{ color: C.danger }}>{error}</div>
          </div>
        )}

        {/* STEP 1: upload */}
        {step === 1 && (
          <div
            className="rounded-lg p-10 text-center"
            style={{ backgroundColor: dragOverExcel ? C.goldSoft : C.card, border: `1px dashed ${dragOverExcel ? C.gold : C.border}` }}
            onDragEnter={(e) => { e.preventDefault(); setDragOverExcel(true); }}
            onDragOver={(e) => e.preventDefault()}
            onDragLeave={() => setDragOverExcel(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOverExcel(false);
              if (e.dataTransfer.files && e.dataTransfer.files.length > 0) handleFiles(e.dataTransfer.files);
            }}
          >
            <div className="flex justify-center mb-4">
              <div className="rounded-full p-4" style={{ backgroundColor: C.goldSoft }}>
                <Upload size={28} style={{ color: C.gold }} />
              </div>
            </div>
            <h2 className="text-lg mb-2" style={{ fontFamily: SERIF }}>Upload source Excel file(s)</h2>
            <p className="text-sm mb-6" style={{ color: C.muted }}>
              Any layout works — select one or multiple .xlsx / .xls files at once and the tool finds
              the header row and matching columns for every sheet.
            </p>
            <button
              onClick={() => fileInputRef.current && fileInputRef.current.click()}
              className="px-5 py-2 rounded text-sm"
              style={{ backgroundColor: C.ink, color: "#fff", fontWeight: 600 }}
            >
              Choose file(s)
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              multiple
              className="hidden"
              onChange={(e) => {
                handleFiles(e.target.files);
                e.target.value = "";
              }}
            />
            <p className="text-xs mt-4" style={{ color: C.muted }}>or drag and drop one or more files here</p>
          </div>
        )}

        {/* STEP 1b: PDF upload */}
        {step === 1 && (
          <div
            className="rounded-lg p-10 text-center mt-4"
            style={{ backgroundColor: dragOverPdf ? C.goldSoft : C.card, border: `1px dashed ${dragOverPdf ? C.gold : C.border}`, opacity: pdfProcessing ? 0.7 : 1 }}
            onDragEnter={(e) => { e.preventDefault(); if (!pdfProcessing) setDragOverPdf(true); }}
            onDragOver={(e) => e.preventDefault()}
            onDragLeave={() => setDragOverPdf(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOverPdf(false);
              if (pdfProcessing) return;
              if (e.dataTransfer.files && e.dataTransfer.files.length > 0) handlePdfFiles(e.dataTransfer.files);
            }}
          >
            <div className="flex justify-center mb-4">
              <div className="rounded-full p-4" style={{ backgroundColor: C.goldSoft }}>
                <FileText size={28} style={{ color: C.gold }} />
              </div>
            </div>
            <h2 className="text-lg mb-2" style={{ fontFamily: SERIF }}>Upload source PDF or image file(s)</h2>
            <p className="text-sm mb-6" style={{ color: C.muted }}>
              Select one or multiple PDFs and photos together — all pages are combined into one list.
              Supports .pdf (any number of pages), .jpg, .png, and .webp.
            </p>
            <button
              onClick={() => !pdfProcessing && pdfInputRef.current && pdfInputRef.current.click()}
              disabled={pdfProcessing}
              className="px-5 py-2 rounded text-sm"
              style={{ backgroundColor: C.ink, color: "#fff", fontWeight: 600 }}
            >
              {pdfProcessing
                ? pdfProgress
                  ? `Reading page ${Math.min(pdfProgress.done + 1, pdfProgress.total)} of ${pdfProgress.total}…`
                  : "Reading file(s)…"
                : "Choose file(s)"}
            </button>
            {pdfProcessing && pdfProgress && pdfProgress.total > 1 && (
              <div className="mx-auto mt-3 rounded overflow-hidden" style={{ maxWidth: 280, height: 6, backgroundColor: C.border }}>
                <div style={{ width: `${Math.round((pdfProgress.done / pdfProgress.total) * 100)}%`, height: "100%", backgroundColor: C.gold, transition: "width 0.3s" }} />
              </div>
            )}
            <input
              ref={pdfInputRef}
              type="file"
              accept=".pdf,.jpg,.jpeg,.png,.webp,application/pdf,image/jpeg,image/png,image/webp"
              multiple
              className="hidden"
              onChange={(e) => {
                handlePdfFiles(e.target.files);
                e.target.value = "";
              }}
            />
            <p className="text-xs mt-4" style={{ color: C.muted }}>or drag and drop one or more files here</p>
          </div>
        )}

        {/* STEP 2: mapping */}
        {step === 2 && aoa && (
          <div className="rounded-lg p-6" style={{ backgroundColor: C.card, border: `1px solid ${C.border}` }}>
            <div className="flex items-center gap-2 mb-1">
              <FileSpreadsheet size={16} style={{ color: C.gold }} />
              <span className="text-sm" style={{ color: C.muted }}>{sourceName}</span>
            </div>
            <h2 className="text-lg mb-1" style={{ fontFamily: SERIF }}>Confirm column mapping</h2>
            {isMultiSheet && (
              <p className="text-sm mb-4" style={{ color: C.gold, fontWeight: 600 }}>
                Sheet {sheetIndex + 1} of {sheetQueue.length}: {currentSheetName}
              </p>
            )}
            {!isMultiSheet && <div className="mb-4" />}

            {mappingAmbiguous && (
              <div className="mb-4 px-4 py-3 rounded flex items-start gap-3" style={{ backgroundColor: C.goldSoft, border: `1px solid ${C.gold}` }}>
                <Sparkles size={18} style={{ color: C.gold, marginTop: 2, flexShrink: 0 }} />
                <div className="text-sm flex-1" style={{ color: C.inkDark }}>
                  <div className="mb-2">
                    {combined
                      ? "Quantity and unit look combined in one cell on this sheet, and it may not split cleanly on its own."
                      : "This sheet's item and/or quantity columns couldn't be auto-mapped."}{" "}
                    Claude can read the raw rows and sort out item / quantity / unit for you.
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={splitWithAI}
                      disabled={aiBusy}
                      className="px-3 py-1.5 rounded text-sm flex items-center gap-1"
                      style={{ backgroundColor: C.gold, color: "#fff", fontWeight: 600, opacity: aiBusy ? 0.7 : 1 }}
                    >
                      <Sparkles size={13} /> {aiSplitting ? "Splitting…" : "Split with AI"}
                    </button>
                    <button
                      type="button"
                      onClick={extractWithAI}
                      disabled={aiBusy}
                      className="px-3 py-1.5 rounded text-sm flex items-center gap-1"
                      style={{ color: C.gold, border: `1px solid ${C.gold}`, fontWeight: 600, opacity: aiBusy ? 0.7 : 1 }}
                    >
                      <Sparkles size={13} /> {aiExtracting ? "Extracting…" : "Extract with AI"}
                    </button>
                  </div>
                  <div className="text-xs mt-2" style={{ color: C.muted }}>
                    "Split with AI" adds AI-parsed item/qty/unit columns here so you can confirm the mapping.
                    "Extract with AI" skips straight to the reviewed item list.
                  </div>
                </div>
              </div>
            )}

            <Field label="Header row" hint="The row that contains column titles like 'Item', 'Qty', 'Unit'. Change this if it was detected incorrectly.">
              <select
                value={headerRow}
                onChange={(e) => onHeaderRowChange(parseInt(e.target.value, 10))}
                className="w-full px-3 py-2 rounded text-sm"
                style={selectStyle}
              >
                {rowCountOptions.map((r) => (
                  <option key={r} value={r}>
                    Row {r + 1}: {(aoa[r] || []).filter(Boolean).slice(0, 5).join(" | ") || "(blank)"}
                  </option>
                ))}
              </select>
            </Field>

            {map.qty == null && !combined && (
              <div className="mb-4 px-4 py-3 rounded flex items-start gap-2" style={{ backgroundColor: C.dangerSoft, border: `1px solid ${C.danger}` }}>
                <AlertTriangle size={18} style={{ color: C.danger, marginTop: 2 }} />
                <div className="text-sm" style={{ color: C.danger }}>
                  No quantity column detected. Items will be imported with a blank quantity — map a "Quantity column" below, or fill quantities in manually on the next step.
                </div>
              </div>
            )}

            <div className="grid grid-cols-1 md:grid-cols-2 gap-x-6">
              <Field label="S.No column" hint="Optional — will be renumbered automatically either way">
                <select value={map.slno ?? ""} onChange={(e) => onMapChange("slno", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">(none — auto-number)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Brand column" hint='Optional — shown as "Brand-Product name"'>
                <select value={map.brand ?? ""} onChange={(e) => onMapChange("brand", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">(none)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Product name column" hint="Required">
                <select value={map.material ?? ""} onChange={(e) => onMapChange("material", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">— select —</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Description column" hint='Optional — shown as "Product name (Description)"'>
                <select value={map.remarks ?? ""} onChange={(e) => onMapChange("remarks", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">(none)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Quantity column" hint="Strongly recommended — leave unmapped only if you'll fill quantities in manually">
                <select value={map.qty ?? ""} onChange={(e) => onMapChange("qty", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">— select —</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Unit / UOM column" hint={combined ? "Disabled — combined mode is on below" : "Optional if quantity and unit are combined"}>
                <select
                  value={map.uom ?? ""}
                  onChange={(e) => onMapChange("uom", e.target.value)}
                  disabled={combined}
                  className="w-full px-3 py-2 rounded text-sm"
                  style={{ ...selectStyle, opacity: combined ? 0.5 : 1 }}
                >
                  <option value="">(none)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="Rate / Price column" hint="Optional — if the source file has a rate, it fills Basic Rate automatically; otherwise left blank to fill in Excel">
                <select value={map.rate ?? ""} onChange={(e) => onMapChange("rate", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">(none)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>

              <Field label="GST % column" hint="Optional — defaults to 18% per item if not mapped">
                <select value={map.gst ?? ""} onChange={(e) => onMapChange("gst", e.target.value)} className="w-full px-3 py-2 rounded text-sm" style={selectStyle}>
                  <option value="">(none — use default)</option>
                  {columns.map((c) => (
                    <option key={c.idx} value={c.idx}>{c.letter}: {c.label}</option>
                  ))}
                </select>
              </Field>
            </div>

            <div className="mt-2 mb-1 flex flex-col gap-2">
              <label className="flex items-center gap-2 text-sm">
                <input type="checkbox" checked={combined} onChange={(e) => onCombinedToggle(e.target.checked)} />
                Quantity and unit are combined in one cell (e.g. "10 kg", "5 Pocket")
              </label>
              <label className="flex items-center gap-2 text-sm">
                <input type="checkbox" checked={appendRemarks} onChange={(e) => onAppendRemarksToggle(e.target.checked)} />
                Append the description column to the item name, in brackets
              </label>
            </div>

            <RepeatModePicker
              value={repeatMode}
              onChange={onRepeatModeChange}
              overallCount={repeatMode === "merge" ? buildItems(aoa, headerRow, map, combined, appendRemarks, "overall").length : items.length}
              shownCount={items.length}
            />

            <div className="flex justify-between mt-6">
              <button onClick={startOver} className="px-4 py-2 rounded text-sm flex items-center gap-1" style={{ color: C.muted, border: `1px solid ${C.border}` }}>
                <ArrowLeft size={14} /> Start over
              </button>
              <button
                disabled={map.material == null}
                onClick={() => {
                  setStep(3);
                  queueAutoDetectCustomer({
                    key: `excel:${sourceName}:${sheetIndex}:${currentSheetName}`,
                    billTo: lastBillToRef.current,
                    aoaRows: aoa,
                    hRow: headerRow,
                    srcName: sheetQueue[sheetIndex]?.fileName || sourceName,
                    shName: currentSheetName,
                    targetItems: items,
                  });
                }}
                className="px-5 py-2 rounded text-sm flex items-center gap-1"
                style={{
                  backgroundColor: map.material == null ? C.border : C.ink,
                  color: "#fff",
                  fontWeight: 600,
                  opacity: map.material == null ? 0.7 : 1,
                }}
              >
                Review items <ArrowRight size={14} />
              </button>
            </div>
          </div>
        )}

        {/* STEP 3: preview & edit */}
        {step === 3 && (
          <div className="rounded-lg p-6" style={{ backgroundColor: C.card, border: `1px solid ${C.border}` }}>
            <h2 className="text-lg mb-1" style={{ fontFamily: SERIF }}>Review the parsed items</h2>
            {isMultiSheet && (
              <p className="text-sm mb-1" style={{ color: C.gold, fontWeight: 600 }}>
                Sheet {sheetIndex + 1} of {sheetQueue.length}: {currentSheetName}
              </p>
            )}
            <p className="text-sm mb-4" style={{ color: C.muted }}>
              {items.length} item{items.length === 1 ? "" : "s"} found.
              {flaggedCount > 0 ? ` ${flaggedCount} row${flaggedCount === 1 ? "" : "s"} highlighted below couldn't be split into quantity + unit automatically — fix them here.` : " Everything parsed cleanly."}
            </p>

            {(!aoa || usedAiExtract) && rawPdfItems && (
              <RepeatModePicker
                value={repeatMode}
                onChange={(mode) => { setMatchStatus(null); setLastRevertedSnapshot(null); onRepeatModeChange(mode); }}
                overallCount={rawPdfItems.length}
                shownCount={items.length}
                note="Switching resets any edits made below."
              />
            )}

            {/* Previous customer purchase matching (Neon + GEMINI_API_KEY_2) */}
            {(() => {
              const selectedCustomer = historyCustomers.find((c) => String(c.id) === String(selectedCustomerId)) || null;
              const matchedCount = items.filter((it) => it.matchedFromHistory || it.rateFromHistory).length;
              const highlightMissing = !selectedCustomer && !historyLoading && !matchBusy;
              return (
                <div
                  className="mt-4 mb-4 p-3.5 rounded"
                  style={{
                    backgroundColor: C.paper,
                    border: `1px solid ${highlightMissing && autoDetectHint?.status === "ambiguous" ? C.gold : C.border}`,
                  }}
                >
                  <div className="flex items-center justify-between gap-2 mb-2 flex-wrap">
                    <div className="text-sm flex items-center gap-1.5" style={{ fontWeight: 600, color: C.inkDark }}>
                      <History size={14} style={{ color: C.gold }} /> Customer for this quotation (previous purchases)
                    </div>
                    <button
                      type="button"
                      onClick={() => setShowHistoryModal(true)}
                      className="text-xs underline"
                      style={{ color: C.ink }}
                    >
                      Manage purchase history
                    </button>
                  </div>

                  {!selectedCustomer && !historyLoading && autoDetectHint?.status === "ambiguous" && (
                    <div className="mb-2 text-xs" style={{ color: C.inkDark }}>
                      Multiple saved customers match <strong>"{autoDetectHint.query}"</strong> ({autoDetectHint.count} found) — pick the exact company below.
                    </div>
                  )}
                  {!selectedCustomer && !historyLoading && autoDetectHint?.status === "none" && !matchStatus && (
                    <div className="mb-2 text-xs" style={{ color: C.muted }}>
                      No company name detected in this file — search &amp; select a saved customer below to match previous product names, or leave blank for a new customer.
                    </div>
                  )}

                  <div className="flex flex-col sm:flex-row gap-2">
                    <CustomerSearchPicker
                      customers={historyCustomers}
                      loading={historyLoading}
                      selectedCustomer={selectedCustomer}
                      isAutoDetected={customerAutoDetected}
                      initialQuery={autoDetectHint?.status === "ambiguous" ? autoDetectHint.query : ""}
                      onSelectCustomer={handleSelectCustomer}
                      onClearCustomer={handleClearCustomer}
                      highlightMissing={highlightMissing && (autoDetectHint?.status === "none" || autoDetectHint?.status === "ambiguous")}
                    />
                    <button
                      type="button"
                      onClick={() => {
                        const clean = revertAllMatchesList(items);
                        setItems(clean);
                        runProductMatch({
                          customerId: selectedCustomerId,
                          customerName: selectedCustomer?.name,
                          targetItems: clean,
                          autoDetected: customerAutoDetected,
                        });
                      }}
                      disabled={matchBusy || !selectedCustomerId || items.length === 0}
                      className="px-4 py-2 rounded text-sm flex items-center justify-center gap-1.5 shrink-0"
                      style={{
                        backgroundColor: !selectedCustomerId ? C.border : C.gold,
                        color: "#fff",
                        fontWeight: 600,
                        opacity: matchBusy ? 0.7 : 1,
                      }}
                    >
                      <Sparkles size={14} /> {matchBusy ? "Matching…" : matchedCount > 0 ? "Re-match" : "Match with AI"}
                    </button>
                  </div>

                  {matchStatus && (
                    <div
                      className="mt-2 px-3 py-2 rounded text-xs flex items-start justify-between gap-2 flex-wrap"
                      style={{
                        backgroundColor:
                          matchStatus.kind === "matched"
                            ? C.goodSoft
                            : matchStatus.kind === "error"
                              ? C.dangerSoft
                              : C.goldSoft,
                        color:
                          matchStatus.kind === "matched"
                            ? C.good
                            : matchStatus.kind === "error"
                              ? C.danger
                              : C.inkDark,
                      }}
                    >
                      <div className="flex items-start gap-2 min-w-0">
                        {matchStatus.kind === "matched" ? (
                          <Check size={14} style={{ marginTop: 1, flexShrink: 0 }} />
                        ) : matchStatus.kind === "error" ? (
                          <AlertTriangle size={14} style={{ marginTop: 1, flexShrink: 0 }} />
                        ) : (
                          <Sparkles size={14} style={{ marginTop: 1, flexShrink: 0, color: C.gold }} />
                        )}
                        <span>{matchStatus.text}</span>
                      </div>
                      {matchedCount > 0 ? (
                        <button
                          type="button"
                          onClick={handleRevertAllMatches}
                          className="inline-flex items-center gap-1 underline shrink-0"
                          style={{ color: C.ink, fontWeight: 600 }}
                        >
                          <Undo2 size={11} /> Revert all ({matchedCount})
                        </button>
                      ) : lastRevertedSnapshot ? (
                        <button
                          type="button"
                          onClick={handleUndoRevertAll}
                          className="inline-flex items-center gap-1 underline shrink-0"
                          style={{ color: C.ink, fontWeight: 600 }}
                        >
                          <RotateCcw size={11} /> Undo ({lastRevertedSnapshot.count})
                        </button>
                      ) : null}
                    </div>
                  )}
                  {!matchStatus && !historyLoading && historyError && (
                    <div className="mt-2 text-xs" style={{ color: C.muted }}>
                      Purchase history unavailable right now ({historyError})
                    </div>
                  )}
                </div>
              );
            })()}

            {/* Uploaded vs. previous purchase rate conflict choice banner */}
            {(() => {
              const conflictItems = items.filter((it) => it.rateConflict);
              if (conflictItems.length === 0) return null;
              const usingPrevious = conflictItems.filter((it) => it.rateChoice === "previous").length;
              const usingUploaded = conflictItems.length - usingPrevious;
              const allUploaded = usingUploaded === conflictItems.length;
              const allPrevious = usingPrevious === conflictItems.length;
              return (
                <div
                  className="mb-4 p-3.5 rounded flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3"
                  style={{ backgroundColor: C.goldSoft, border: `1px solid ${C.gold}` }}
                >
                  <div className="text-xs sm:text-sm min-w-0" style={{ color: C.inkDark }}>
                    <strong>
                      {conflictItems.length} item{conflictItems.length === 1 ? " has" : "s have"} both an uploaded rate and a different previous rate.
                    </strong>{" "}
                    <span style={{ color: C.text }}>
                      Which rate should we use?
                      {!allUploaded && !allPrevious && ` (Currently: ${usingUploaded} uploaded, ${usingPrevious} previous)`}
                    </span>
                  </div>
                  <div className="flex items-center gap-2 shrink-0 flex-wrap">
                    <button
                      type="button"
                      onClick={() => applyRateChoiceAll("uploaded")}
                      className="px-3 py-1.5 rounded text-xs"
                      style={{
                        backgroundColor: allUploaded ? C.ink : C.card,
                        color: allUploaded ? "#fff" : C.inkDark,
                        border: `1px solid ${allUploaded ? C.ink : C.border}`,
                        fontWeight: 600,
                      }}
                    >
                      {allUploaded ? "✓ " : ""}Keep Uploaded Rate
                    </button>
                    <button
                      type="button"
                      onClick={() => applyRateChoiceAll("previous")}
                      className="px-3 py-1.5 rounded text-xs"
                      style={{
                        backgroundColor: allPrevious ? C.gold : C.card,
                        color: allPrevious ? "#fff" : C.inkDark,
                        border: `1px solid ${allPrevious ? C.gold : C.border}`,
                        fontWeight: 600,
                      }}
                    >
                      {allPrevious ? "✓ " : ""}Use Previous Rate
                    </button>
                  </div>
                </div>
              );
            })()}

            <div className="overflow-x-auto mb-4 rounded" style={{ border: `1px solid ${C.border}` }}>
              <table className="w-full text-sm" style={{ borderCollapse: "collapse" }}>
                <thead>
                  <tr style={{ backgroundColor: C.paperDark }}>
                    <th className="px-2 py-2 text-left" style={{ width: 40 }}>#</th>
                    <th className="px-2 py-2 text-left">Material</th>
                    <th className="px-2 py-2 text-left" style={{ width: 90 }}>Qty</th>
                    <th className="px-2 py-2 text-left" style={{ width: 110 }}>Uom</th>
                    <th className="px-2 py-2 text-left" style={{ width: 100 }}>Rate</th>
                    <th className="px-2 py-2 text-left" style={{ width: 90 }}>GST%</th>
                    <th className="px-2 py-2" style={{ width: 40 }}></th>
                  </tr>
                </thead>
                <tbody>
                  {items.map((it, i) => (
                    <tr key={i} style={{ backgroundColor: it.flagged ? C.dangerSoft : i % 2 ? "#fff" : C.paper, borderTop: `1px solid ${C.border}` }}>
                      <td className="px-2 py-1" style={{ color: C.muted }}>{i + 1}</td>
                      <td className="px-2 py-1">
                        <input
                          value={it.material}
                          onChange={(e) => updateItem(i, "material", e.target.value)}
                          className="w-full px-2 py-1 rounded text-sm"
                          style={{ border: `1px solid ${it.matchedFromHistory ? C.gold : C.border}` }}
                        />
                        {it.matchedFromHistory && it.originalMaterial && (
                          <div className="flex items-center gap-2 mt-1 text-xs" style={{ color: C.gold }}>
                            <span>was: {it.originalMaterial}</span>
                            <button
                              type="button"
                              onClick={() => revertItemMatch(i)}
                              className="inline-flex items-center gap-0.5 underline"
                              style={{ color: C.ink, fontWeight: 600 }}
                            >
                              <Undo2 size={11} /> Revert
                            </button>
                          </div>
                        )}
                      </td>
                      <td className="px-2 py-1">
                        <input
                          type="number"
                          value={it.qty}
                          onChange={(e) => updateItem(i, "qty", e.target.value === "" ? "" : parseFloat(e.target.value))}
                          className="w-full px-2 py-1 rounded text-sm"
                          style={{ border: `1px solid ${it.flagged ? C.danger : C.border}` }}
                        />
                      </td>
                      <td className="px-2 py-1">
                        <input
                          value={it.uom}
                          onChange={(e) => updateItem(i, "uom", e.target.value)}
                          className="w-full px-2 py-1 rounded text-sm"
                          style={{ border: `1px solid ${C.border}` }}
                        />
                      </td>
                      <td className="px-2 py-1">
                        <input
                          type="number"
                          value={it.rate}
                          onChange={(e) => updateItem(i, "rate", e.target.value === "" ? "" : parseFloat(e.target.value))}
                          placeholder="—"
                          className="w-full px-2 py-1 rounded text-sm"
                          style={{ border: `1px solid ${it.rateFromHistory || it.rateConflict ? C.gold : C.border}` }}
                        />
                        {it.rateConflict ? (
                          <button
                            type="button"
                            onClick={() => toggleRowRateChoice(i)}
                            className="mt-1 text-xs underline text-left block"
                            style={{ color: it.rateChoice === "previous" ? C.gold : C.ink, fontWeight: 600 }}
                            title={
                              it.rateChoice === "previous"
                                ? "Click to switch back to uploaded rate"
                                : "Click to use previous purchase rate"
                            }
                          >
                            {it.rateChoice === "previous"
                              ? `uploaded: ${it.originalRate}`
                              : `prev: ${it.historyRate}`}
                          </button>
                        ) : it.rateFromHistory ? (
                          <div className="flex items-center gap-1.5 mt-1 text-xs" style={{ color: C.gold }}>
                            <span className="truncate">
                              {it.originalRate !== "" && it.originalRate !== undefined && it.originalRate !== null && Number(it.originalRate) !== Number(it.rate)
                                ? `was: ${it.originalRate}`
                                : "from history"}
                            </span>
                            <button
                              type="button"
                              onClick={() => revertItemRate(i)}
                              className="inline-flex items-center gap-0.5 underline shrink-0"
                              style={{ color: C.ink, fontWeight: 600 }}
                              title="Revert price to uploaded value"
                              aria-label="Revert price"
                            >
                              <Undo2 size={10} />
                            </button>
                          </div>
                        ) : null}
                      </td>
                      <td className="px-2 py-1">
                        <input
                          type="number"
                          value={it.gst}
                          onChange={(e) => updateItem(i, "gst", e.target.value === "" ? "" : parseFloat(e.target.value))}
                          placeholder="18"
                          className="w-full px-2 py-1 rounded text-sm"
                          style={{ border: `1px solid ${C.border}` }}
                        />
                      </td>
                      <td className="px-2 py-1 text-center">
                        <button onClick={() => removeItem(i)} title="Remove row" aria-label="Remove row">
                          <Trash2 size={14} style={{ color: C.muted }} />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <button onClick={addItem} className="text-sm flex items-center gap-1 mb-6" style={{ color: C.ink, fontWeight: 600 }}>
              <Plus size={14} /> Add row
            </button>

            <div className="flex justify-between">
              <button onClick={() => { setUsedAiExtract(false); setStep(aoa ? 2 : 1); }} className="px-4 py-2 rounded text-sm flex items-center gap-1" style={{ color: C.muted, border: `1px solid ${C.border}` }}>
                <ArrowLeft size={14} /> {aoa ? "Back to mapping" : "Back to upload"}
              </button>
              <button
                disabled={items.length === 0}
                onClick={finishSheetOrContinue}
                className="px-5 py-2 rounded text-sm flex items-center gap-1"
                style={{ backgroundColor: items.length === 0 ? C.border : C.ink, color: "#fff", fontWeight: 600 }}
              >
                {sheetIndex + 1 < sheetQueue.length ? (
                  <>Next sheet <ArrowRight size={14} /></>
                ) : (
                  <>Continue <ArrowRight size={14} /></>
                )}
              </button>
            </div>
          </div>
        )}

        {/* STEP 4: quote details */}
        {step === 4 && (
          <div className="rounded-lg p-6" style={{ backgroundColor: C.card, border: `1px solid ${C.border}` }}>
            <h2 className="text-lg mb-1" style={{ fontFamily: SERIF }}>Quotation details</h2>
            <p className="text-sm mb-5" style={{ color: C.muted }}>
              This fills the fixed header of your quotation. Basic Rate is filled in automatically where a Rate/Price column was mapped (otherwise left blank), and GST% uses a mapped GST column or defaults to 18% per item — the Total, GST amount and Nett Amount formulas are already wired to those cells.
              {sheetResults.length > 1
                ? ` These details are shared across all ${sheetResults.length} quotation tabs in the output file.`
                : ""}
            </p>

            {billToFound && (
              <p className="text-sm mb-4 px-3 py-2 rounded" style={{ background: C.goldSoft, color: C.muted }}>
                The "To" details below were read from the uploaded bill's billing address — please check them before downloading.
              </p>
            )}

            <Field label="To — Company Name">
              <input
                type="text"
                value={formInfo.toCompany}
                onChange={(e) => setFormInfo({ ...formInfo, toCompany: e.target.value })}
                placeholder="Client Company Pvt Ltd"
                className="w-full px-3 py-2 rounded text-sm"
                style={selectStyle}
              />
            </Field>

            <Field label="Address" hint="Up to 3 lines: street, area, city/pincode.">
              <textarea
                rows={3}
                value={formInfo.toAddress}
                onChange={(e) => setFormInfo({ ...formInfo, toAddress: e.target.value })}
                placeholder={"5th Floor, Example Street\nSome Nagar\nChennai - 600 035"}
                className="w-full px-3 py-2 rounded text-sm"
                style={{ ...selectStyle }}
              />
            </Field>

            <Field label="Name" hint="Contact person at the recipient company (optional).">
              <input
                type="text"
                value={formInfo.toName}
                onChange={(e) => setFormInfo({ ...formInfo, toName: e.target.value })}
                placeholder="Contact person's name"
                className="w-full px-3 py-2 rounded text-sm"
                style={selectStyle}
              />
            </Field>

            <div className="grid grid-cols-2 gap-4">
              <Field label="Mobile Number">
                <input
                  type="text"
                  value={formInfo.toMobile}
                  onChange={(e) => setFormInfo({ ...formInfo, toMobile: e.target.value })}
                  placeholder="044-0000000"
                  className="w-full px-3 py-2 rounded text-sm"
                  style={selectStyle}
                />
              </Field>

              <Field label="Email">
                <input
                  type="email"
                  value={formInfo.toEmail}
                  onChange={(e) => setFormInfo({ ...formInfo, toEmail: e.target.value })}
                  placeholder="client@example.com"
                  className="w-full px-3 py-2 rounded text-sm"
                  style={selectStyle}
                />
              </Field>
            </div>

            <Field label="Date">
              <input
                type="date"
                value={formInfo.date}
                onChange={(e) => setFormInfo({ ...formInfo, date: e.target.value })}
                className="w-full px-3 py-2 rounded text-sm"
                style={selectStyle}
              />
            </Field>

            <Field label="Authorised signatory" hint="Shown at the bottom of the quotation.">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {Object.entries(SIGNATORIES).map(([key, s]) => {
                  const active = formInfo.signatory === key;
                  return (
                    <button
                      type="button"
                      key={key}
                      onClick={() => setFormInfo({ ...formInfo, signatory: key })}
                      className="text-left px-3 py-2 rounded"
                      style={{
                        border: `2px solid ${active ? C.gold : C.border}`,
                        backgroundColor: active ? C.goldSoft : "#fff",
                      }}
                    >
                      <div className="text-sm" style={{ fontWeight: 600, color: C.text }}>{s.name}</div>
                      <div className="text-xs" style={{ color: C.muted }}>{s.designation}</div>
                      <div className="text-xs" style={{ color: C.muted }}>{s.number}</div>
                    </button>
                  );
                })}
              </div>
            </Field>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-x-6">
              <Field label="Subject" hint='Used as: "Quotation for Supply of ___ Products"'>
                <input
                  value={formInfo.category}
                  onChange={(e) => setFormInfo({ ...formInfo, category: e.target.value })}
                  placeholder="Pantry & Housekeeping"
                  className="w-full px-3 py-2 rounded text-sm"
                  style={selectStyle}
                />
              </Field>
            </div>

            <Field label="Output file name">
              <input
                value={formInfo.fileName}
                onChange={(e) => setFormInfo({ ...formInfo, fileName: e.target.value })}
                className="w-full px-3 py-2 rounded text-sm"
                style={selectStyle}
              />
            </Field>

            <div className="flex justify-between mt-4">
              <button onClick={() => setStep(3)} className="px-4 py-2 rounded text-sm flex items-center gap-1" style={{ color: C.muted, border: `1px solid ${C.border}` }}>
                <ArrowLeft size={14} /> Back
              </button>
              <button
                onClick={generate}
                disabled={generating}
                className="px-5 py-2 rounded text-sm flex items-center gap-1"
                style={{ backgroundColor: C.gold, color: "#fff", fontWeight: 600, opacity: generating ? 0.7 : 1 }}
              >
                {generating ? "Generating…" : "Generate quotation"} <Download size={14} />
              </button>
            </div>
          </div>
        )}

        {/* STEP 5: done */}
        {step === 5 && (
          <div className="rounded-lg p-10 text-center" style={{ backgroundColor: C.card, border: `1px solid ${C.border}` }}>
            <div className="flex justify-center mb-4">
              <div className="rounded-full p-4" style={{ backgroundColor: C.goodSoft }}>
                <Check size={28} style={{ color: C.good }} />
              </div>
            </div>
            <h2 className="text-lg mb-2" style={{ fontFamily: SERIF }}>Quotation generated</h2>
            <p className="text-sm mb-6" style={{ color: C.muted }}>
              "{formInfo.fileName}" has been downloaded
              {sheetResults.length > 1
                ? ` with ${sheetResults.length} quotation tabs (one per sheet), totaling ${sheetResults.reduce((sum, s) => sum + s.items.length, 0)} items`
                : ` with ${sheetResults[0]?.items.length ?? items.length} item${(sheetResults[0]?.items.length ?? items.length) === 1 ? "" : "s"}`}
              , built directly on your original template file —
              same colors, fonts and borders. Open it in Excel to fill in any remaining Basic Rate — GST%, Total, GST amount and Nett Amount are already filled in or will calculate automatically.
            </p>
            <button onClick={startOver} className="px-5 py-2 rounded text-sm flex items-center gap-2 mx-auto" style={{ backgroundColor: C.ink, color: "#fff", fontWeight: 600 }}>
              <RotateCcw size={14} /> Build another quotation
            </button>
          </div>
        )}
      </div>

      {showHistoryModal && (
        <PurchaseHistoryModal
          onClose={() => setShowHistoryModal(false)}
          customers={historyCustomers}
          loadingCustomers={historyLoading}
          dbError={historyError}
          onRefreshCustomers={loadHistoryCustomers}
        />
      )}
    </div>
  );
}
