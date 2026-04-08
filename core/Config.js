/*********************************
 * Config.gs — shared constants & common helpers
 *********************************/

// Sheet names
const CONTROL_SHEET = "ThemeRules";
const FEEDS_SHEET   = "RSS Feeds";
const RAW_SHEET     = "Raw Articles";
const PICKS_SHEET   = "Weekly Picks";
const REPO_SHEET    = "Article Repository";

// Archive defaults
// Script properties can still override this at runtime.
const DEFAULT_REPO_FOLDER_ID = "1DA7VkuxMqK4WZn9hdy6NK6CFrMA3M_ld";

// Ingest behavior
const INGEST_ALL_ARTICLES = false;   // set true to ingest even if no rule matches
const INGEST_PRUNE_DAYS = 7;        // daily raw prune retention window

// Shared browser User-Agent for fetching web pages (used by articlefetch, ingest enrichment, pdf)
const BROWSER_USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36";

/* ========= Shared URL normalizer =========
 * Single canonical normalizer used across the codebase.
 * Protocol -> https, trailing slashes stripped, hash removed.
 */
function sanitizeHttpUrl_(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";

  const directMatch = raw.match(/https?:\/\/[^\s"'<>\\]+/i);
  let candidate = directMatch ? directMatch[0] : raw;

  candidate = candidate
    .replace(/[),.;]+$/g, "")
    .replace(/^http:\/\//i, "https://")
    .trim();

  return candidate;
}

function isCorruptedUrlString_(value) {
  const raw = String(value || "");
  if (!raw) return false;
  if (/[\r\n\t]/.test(raw)) return true;
  if (/(\/\*|\*\/|<script\b|<\/script>|\bfunction\b|\bvar\b\s)/i.test(raw)) return true;
  const allUrls = raw.match(/https?:\/\/[^\s"'<>\\]+/gi) || [];
  return allUrls.length > 1;
}

function normalizeDriveId_(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (!raw.includes("drive.google.com")) return raw;

  const match =
    raw.match(/\/folders\/([a-zA-Z0-9_-]+)/i) ||
    raw.match(/\/d\/([a-zA-Z0-9_-]+)/i) ||
    raw.match(/[?&]id=([a-zA-Z0-9_-]+)/i);
  return match ? match[1] : raw;
}

function normalizeLink_(url) {
  const s = sanitizeHttpUrl_(url);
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

/* ========= Shared HTML escaping ========= */
function escapeHtml_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/* ========= Shared HTML entity decoder ========= */
function decodeHtmlEntities_(s) {
  return String(s || "")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#x27;/gi, "'")
    .replace(/&#x2F;/gi, "/");
}

/* ========= Shared image proxy URL builder ========= */
function buildImageProxyUrl_(url) {
  const clean = String(url || "").trim();
  if (!clean) return "";
  const encoded = encodeURIComponent(clean);
  return "https://images.weserv.nl/?url=" + encoded + "&output=jpg";
}

/* ========= Shared safe filename sanitizer ========= */
function safeFilename_(name, fallback) {
  var fb = fallback || "file";
  const cleaned = String(name || fb)
    .replace(/[\\\/:*?"<>|]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  return cleaned.slice(0, 140) || fb;
}

/* ========= Demo mode check ========= */
function isDemoMode_() {
  return PropertiesService.getScriptProperties().getProperty("DEMO_MODE") === "true";
}

/* ========= Custom prompt override ========= */
function getCustomPrompt_(propertyKey, defaultValue) {
  var custom = PropertiesService.getScriptProperties().getProperty(propertyKey);
  return (custom && custom.trim()) ? custom.trim() : defaultValue;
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
