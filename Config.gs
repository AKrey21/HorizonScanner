/*********************************
 * Config.gs — shared constants & common helpers
 *********************************/

// Sheet names
const CONTROL_SHEET = "ThemeRules";
const FEEDS_SHEET   = "RSS Feeds";
const RAW_SHEET     = "Raw Articles";
const PICKS_SHEET   = "Weekly Picks";
const REPO_SHEET    = "Article Repository";

// Ingest behavior
const INGEST_ALL_ARTICLES = false;   // set true to ingest even if no rule matches
const INGEST_PRUNE_DAYS = 14;       // daily raw prune retention window

// Shared browser User-Agent for fetching web pages (used by articlefetch, ingest enrichment, pdf)
const BROWSER_USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36";

// Jina Reader API — free tier with API key for JS-rendered article extraction
const JINA_READER_BASE_URL = "https://r.jina.ai/";
const JINA_KEY_PROP = "Jina_Key";

/* ========= Shared URL normalizer =========
 * Single canonical normalizer used across the codebase.
 * Protocol -> https, trailing slashes stripped, hash removed.
 */
function normalizeLink_(url) {
  const s = String(url || "").trim();
  if (!s) return "";
  // Known tracking / analytics parameters to strip for better dedup
  const TRACKING_PARAMS = [
    "utm_source", "utm_medium", "utm_campaign", "utm_term", "utm_content", "utm_id",
    "fbclid", "gclid", "gclsrc", "mc_cid", "mc_eid",
    "msclkid", "twclid", "igshid", "s", "si"
  ];
  try {
    const u = new URL(s.replace(/^http:\/\//i, "https://"));
    u.hash = "";
    TRACKING_PARAMS.forEach(p => u.searchParams.delete(p));
    return u.toString().replace(/\/+$/, "");
  } catch (e) {
    var cleaned = s.replace(/^http:\/\//i, "https://");
    cleaned = cleaned.replace(/[?&](utm_\w+|fbclid|gclid|gclsrc|mc_[ce]id|msclkid|twclid|igshid)=[^&#]*/g, "");
    cleaned = cleaned.replace(/\?$/, "").replace(/\?&/, "?");
    return cleaned.replace(/\/+$/, "");
  }
}

/* ========= Shared header map builder =========
 * headerRow: array of header cell values
 * Returns: { normalizedKey: 1-based column index }
 */
function headerMap_(headerRow) {
  const map = {};
  (headerRow || []).forEach((h, i) => {
    const key = String(h || "").trim().toLowerCase();
    if (key) map[key] = i + 1;
  });
  return map;
}

/* ========= Shared "is LLM recommended" check =========
 * Used by UI.gs, report.gs, and RawLlmSearch.gs
 */
function isLlmRecommended_(llm) {
  const raw = String((llm && (llm.publish_recommendation || llm.recommendation)) || "").trim().toLowerCase();
  if (!raw) return false;
  return ["publish", "maybe", "recommend", "recommended", "feature", "include", "yes", "y"]
    .some(token => raw === token || raw.includes(token));
}

/* ========= Shared safe date parse ========= */
function safeDateMs_(v) {
  const t = new Date(v).getTime();
  return isNaN(t) ? 0 : t;
}

/* ========= Shared safe JSON parser ========= */
function safeParseJsonObject_(text) {
  if (!text) return null;
  try {
    const obj = JSON.parse(text);
    if (obj && typeof obj === "object") return obj;
  } catch (e) {}
  const m = String(text).match(/\{[\s\S]*\}/);
  if (!m) return null;
  try {
    const obj = JSON.parse(m[0]);
    if (obj && typeof obj === "object") return obj;
  } catch (e) {}
  return null;
}
