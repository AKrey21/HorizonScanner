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

/* ========= Shared HTML/XML entity decoder =========
 * Handles named entities (&amp; &lt; &gt; &quot; &apos; etc.),
 * decimal numeric (&#39;), and hex numeric (&#x27;) character references.
 * Used to clean titles from RSS CDATA sections where XmlService.getText()
 * returns literal entity strings like &#x27; instead of decoded characters.
 */
function decodeXmlEntities_(s) {
  if (!s) return "";
  var NAMED = {
    amp: "&", lt: "<", gt: ">", quot: '"', apos: "'",
    nbsp: "\u00A0", ndash: "\u2013", mdash: "\u2014",
    lsquo: "\u2018", rsquo: "\u2019", ldquo: "\u201C", rdquo: "\u201D"
  };
  return String(s).replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, function(match, entity) {
    if (entity.charAt(0) === "#") {
      var code;
      if (entity.charAt(1) === "x" || entity.charAt(1) === "X") {
        code = parseInt(entity.substring(2), 16);
      } else {
        code = parseInt(entity.substring(1), 10);
      }
      if (!isNaN(code) && code > 0) return String.fromCharCode(code);
      return match;
    }
    var lower = entity.toLowerCase();
    return NAMED[lower] !== undefined ? NAMED[lower] : match;
  });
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
