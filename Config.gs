/*********************************
 * Config.gs — shared constants & common helpers
 *********************************/

// Sheet names
const CONTROL_SHEET = "ThemeRules";
const FEEDS_SHEET   = "RSS Feeds";
const RAW_SHEET     = "Raw Articles";
const PICKS_SHEET   = "Weekly Picks";

// Ingest behavior
const INGEST_ALL_ARTICLES = false;   // set true to ingest even if no rule matches
const INGEST_PRUNE_DAYS = 14;       // daily raw prune retention window

// Recommendation diversity caps — prevent any single theme/POI/source
// from dominating the recommended articles list.
const DIVERSITY_CAP_PER_THEME  = 3;  // max recommended articles per Theme
const DIVERSITY_CAP_PER_POI    = 2;  // max recommended articles per POI
const DIVERSITY_CAP_PER_SOURCE = 2;  // max recommended articles per Source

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
