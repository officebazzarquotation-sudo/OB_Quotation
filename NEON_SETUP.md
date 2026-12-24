# Neon Postgres Setup Guide

This project uses **Neon Postgres** to store previous customer purchase history and **Gemini AI (`GEMINI_API_KEY_2`)** to match uploaded items against each customer's previous product names.

## 1. Create the Neon Database on Vercel
1. Open your **obquotation** project in the Vercel Dashboard.
2. Go to **Storage** → **Create Database** → choose **Neon** (Serverless Postgres).
3. Follow the prompts to create and connect it to the **obquotation** project (Production + Preview).
   - Vercel automatically adds `DATABASE_URL` to your Environment Variables.
   - *(Alternatively, create a free project at https://neon.tech and copy its pooled connection string into Vercel → Settings → Environment Variables as `DATABASE_URL`.)*

## 2. Verify Environment Variables on Vercel
Make sure these are set under **Settings → Environment Variables**:
- `DATABASE_URL` — Neon Postgres connection string
- `GEMINI_API_KEY` — used by `/api/extract-pdf` (PDF/photo extraction & messy Excel split)
- `GEMINI_API_KEY_2` — used by `/api/match-products` (matching uploaded items against previous purchases)
- *(Optional)* `GEMINI_MATCH_MODEL` — defaults to `gemini-3.5-flash-lite`

## 3. Database Schema
The API routes automatically create the tables on first request (`CREATE TABLE IF NOT EXISTS`). If you prefer to create them manually, run [db/schema.sql](db/schema.sql) in Neon's SQL Editor:
- `customers` (`id`, `name`, `name_norm`, `mobile`, `email`, timestamps)
- `customer_purchases` (`id`, `customer_id`, `product_name`, `product_name_norm`, `uom`, `last_rate`, `gst_percent`, `last_purchased_at`)

## 4. Upload Previous Purchase History
1. Open the app and click **Purchase History** in the top-right corner.
2. Upload an `.xlsx`, `.xls`, or `.csv` file containing at least:
   - **Customer** (required)
   - **Product** (required)
   - Optional: `UOM`, `Rate`, `GST%`, `Mobile`, `Email`
3. Confirm the detected column mapping and click **Import to Neon**.

## 5. How Matching Works During Quotation Building
- **PDF / photo upload:** When buyer details (`Bill To`) are extracted, Step 3 automatically checks Neon for that customer and matches items using exact + `GEMINI_API_KEY_2` AI matching.
- **Excel upload:** On **Step 3 (Review items)**, pick a saved customer from the dropdown and click **Match with AI**.
- **New customer / unmatched item:** Uploaded product names are kept exactly as-is.
- **Matched item:** Replaced with the exact canonical product name from Neon, with a **`was: <original>`** label and a one-click **Revert** button.

## 6. Redeploy
After adding `DATABASE_URL`, trigger a **Redeploy** in Vercel so the new environment variable is picked up by the serverless functions.
