// Shared helper for calling Gemini with automatic retries on transient spikes
// (429 rate limits, 500/502/503/504 high-demand errors, or brief network glitches).

const RETRYABLE_STATUSES = new Set([429, 500, 502, 503, 504]);
const RETRYABLE_MSG_RE = /high demand|overloaded|temporarily unavailable|try again later|rate limit|resource exhausted/i;

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export async function fetchGeminiWithRetry(endpoint, payload, { maxAttempts = 3, baseDelayMs = 1200 } = {}) {
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const upstream = await fetch(endpoint, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await upstream.json().catch(() => null);
      if (upstream.ok) {
        return { data };
      }

      const message = data?.error?.message || `Gemini API error (status ${upstream.status}).`;
      const isRetryable = RETRYABLE_STATUSES.has(upstream.status) || RETRYABLE_MSG_RE.test(message);
      const err = new Error(message);
      err.status = upstream.status === 429 ? 429 : upstream.status >= 500 ? 502 : upstream.status;
      lastErr = err;

      if (isRetryable && attempt < maxAttempts) {
        const jitter = Math.floor(Math.random() * 300);
        await sleep(baseDelayMs * Math.pow(2, attempt - 1) + jitter);
        continue;
      }
      throw err;
    } catch (err) {
      if (err === lastErr) throw err;
      const netErr = new Error(err?.message || "Failed to contact Gemini API.");
      netErr.status = 502;
      lastErr = netErr;
      if (attempt < maxAttempts) {
        const jitter = Math.floor(Math.random() * 300);
        await sleep(baseDelayMs * Math.pow(2, attempt - 1) + jitter);
        continue;
      }
      throw netErr;
    }
  }
  throw lastErr || new Error("Failed to contact Gemini API.");
}
