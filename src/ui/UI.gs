/*********************************
 * UI.gs — FutureScans UI Backend
 * - Web App entry (doGet)
 * - Sidebar entry (optional)
 * - include() helper for HTML templating
 * - Web-app-safe spreadsheet getter (openById)
 * - RSS feeds UI APIs
 * - Raw articles UI APIs
 *********************************/

/** ====== Core (previously UI_Core.gs) ====== */

const SPREADSHEET_ID = "1TZ6QknTE3LLQtn34UrzOYRHOakZG_QlhyGtruooNGW4";
const THEME_RULES_START_ROW = 5; // ThemeRules data starts at row 5

const UI_FEEDS_RESPONSE_SCHEMA = {
  type: "object",
  properties: {
    feeds: { type: "array", items: { type: "string" } }
  },
  required: ["feeds"]
};

function onOpen() {
  try {
    if (typeof ingest_ensureDailyRawIngestTrigger_ === "function") {
      ingest_ensureDailyRawIngestTrigger_();
    }
    ui_addHorizonScannerMenu_();
  } catch (err) {
    console.log("Failed to ensure daily raw ingest trigger:", err);
  }
}

function ui_addHorizonScannerMenu_() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("HorizonScanner")
      .addItem("Run daily raw ingest now", "ui_runDailyRawIngestNow_")
      .addItem("Install daily raw ingest trigger", "ui_installDailyRawIngestTrigger_")
      .addItem("Check raw ingest trigger status", "ui_checkDailyRawIngestTrigger_")
      .addSeparator()
      .addItem("Set repo archive folder", "ui_setRepoArchiveFolder_")
      .addItem("Check repo archive settings", "ui_checkRepoArchiveSettings_")
      .addToUi();
  } catch (err) {
    console.log("Failed to create HorizonScanner menu:", err);
  }
}

function ui_installDailyRawIngestTrigger_() {
  if (typeof ingest_setupDailyRawIngestTrigger_ !== "function") {
    SpreadsheetApp.getUi().alert("Ingest setup function not available.");
    return;
  }
  var res = ingest_setupDailyRawIngestTrigger_();
  SpreadsheetApp.getUi().alert(
    "Daily raw ingest trigger installed.\nHandler: " + res.handler + "\nHour: " + res.atHour
  );
}

function ui_checkDailyRawIngestTrigger_() {
  const handler = "ingest_dailyRawArticles_";
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction?.() === handler);

  const propKeys = [
    ["RAW_INGEST_LAST_RUN",          "Last run"],
    ["RAW_INGEST_LAST_STATUS",       "Last status"],
    ["RAW_INGEST_LAST_RUNTIME_MS",   "Last runtime (ms)"],
    ["RAW_INGEST_LAST_STOPPED_EARLY","Stopped early"],
    ["RAW_INGEST_LAST_MESSAGE",      "Last message"],
    ["RAW_INGEST_LAST_ERRORS",       "Last errors"]
  ];

  let status = exists ? "Daily raw ingest trigger is installed." : "Daily raw ingest trigger is not installed.";
  try {
    const props = PropertiesService.getScriptProperties();
    propKeys.forEach(([key, label]) => {
      const val = props.getProperty(key) || "";
      if (val) status += `\n${label}: ${val}`;
    });
  } catch (err) { /* ignore */ }

  SpreadsheetApp.getUi().alert(status);
}

function ui_runDailyRawIngestNow_() {
  if (typeof ingest_dailyRawArticles_ !== "function") {
    SpreadsheetApp.getUi().alert("Daily ingest function not available.");
    return;
  }
  var res;
  try {
    res = ingest_dailyRawArticles_();
  } catch (err) {
    SpreadsheetApp.getUi().alert("Daily ingest failed to run: " + (err && err.message ? err.message : err));
    return;
  }
  var summary = res && res.message ? res.message : "Daily ingest completed.";
  if (res && res.errors && res.errors.length) {
    summary += "\nErrors: " + res.errors.slice(0, 3).join(" | ");
  }
  SpreadsheetApp.getUi().alert(summary);
}

function ui_setRepoArchiveFolder_() {
  var folderId = "";
  if (typeof DEFAULT_REPO_FOLDER_ID !== "undefined") {
    folderId = String(DEFAULT_REPO_FOLDER_ID || "").trim();
  }
  if (!folderId) {
    SpreadsheetApp.getUi().alert("No default repo archive folder ID is configured in code.");
    return;
  }

  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty("REPO_FOLDER_ID", folderId);
    SpreadsheetApp.getUi().alert(
      "Repository archive folder saved.\nREPO_FOLDER_ID = " + folderId
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert("Failed to save REPO_FOLDER_ID: " + (err && err.message ? err.message : err));
  }
}

function ui_checkRepoArchiveSettings_() {
  var messages = [];
  try {
    var props = PropertiesService.getScriptProperties();
    var propFolderId = String(props.getProperty("REPO_FOLDER_ID") || "").trim();
    messages.push("REPO_FOLDER_ID: " + (propFolderId || "(not set)"));
  } catch (err) {
    messages.push("REPO_FOLDER_ID: (could not read script properties)");
  }

  try {
    var sheetName = (typeof repo_getRepoSheetName_ === "function")
      ? repo_getRepoSheetName_()
      : String(typeof REPO_SHEET !== "undefined" ? REPO_SHEET : "");
    messages.push("Repo sheet: " + (sheetName || "(not configured)"));
  } catch (err) {
    messages.push("Repo sheet: (error resolving repo sheet)");
  }

  if (typeof DEFAULT_REPO_FOLDER_ID !== "undefined") {
    messages.push("Default repo folder: " + (String(DEFAULT_REPO_FOLDER_ID || "").trim() || "(not configured)"));
  }

  SpreadsheetApp.getUi().alert(messages.join("\n"));
}

// ✅ Web App entry — MUST use template evaluate() or your <? ?> includes will print as text
function doGet() {
  const t = createTemplateFromProjectFile_("Index");
  return t.evaluate()
    .setTitle("FutureScans")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function createTemplateFromProjectFile_(filename) {
  return withProjectHtmlFile_(filename, function(name) {
    return HtmlService.createTemplateFromFile(name);
  });
}

function getProjectHtmlContent_(filename) {
  return withProjectHtmlFile_(filename, function(name) {
    return HtmlService.createHtmlOutputFromFile(name).getContent();
  });
}

function withProjectHtmlFile_(filename, fn) {
  const candidates = getProjectHtmlFileCandidates_(filename);
  let lastMissing = null;

  for (var i = 0; i < candidates.length; i++) {
    const candidate = candidates[i];
    try {
      return fn(candidate);
    } catch (err) {
      const msg = String(err && err.message ? err.message : err || "");
      if (msg.indexOf("No HTML file named") >= 0) {
        lastMissing = err;
        continue;
      }
      throw err;
    }
  }

  if (lastMissing) throw lastMissing;
  throw new Error('No HTML file name provided.');
}

function getProjectHtmlFileCandidates_(filename) {
  const raw = String(filename || "").trim().replace(/\.html$/i, "");
  if (!raw) return [];

  const out = [];
  const seen = {};
  const add = function(value) {
    const key = String(value || "").trim();
    if (!key || seen[key]) return;
    seen[key] = true;
    out.push(key);
  };

  const baseName = raw.split("/").pop();
  const lowerBase = baseName.toLowerCase();
  const titleBase = lowerBase ? lowerBase.charAt(0).toUpperCase() + lowerBase.slice(1) : baseName;

  add(raw);
  add(baseName);
  add(lowerBase);
  add(titleBase);
  add("html/" + baseName);
  add("html/" + lowerBase);
  add("html/" + titleBase);

  return out;
}

// include helper for index.html
function include(filename) {
  const name = String(filename || "").trim();
  if (!name) return "";
  if (name === "Picks" || name === "ReportPage") return ""; // legacy partials removed
  return getProjectHtmlContent_(name);
}

// Web-app-safe
function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// Approved picks: ui_getApprovedPicks, rpt_getApprovedPicks_, rpt_getApprovedPicksFromLlm_,
// rpt_getWeeklyPicks_ → defined in report.gs; shared helpers in Config.gs

/** Sheet name getters (constants in Config.gs) */
function getControlSheetName_()      { return CONTROL_SHEET; }
function getRawArticlesSheetName_()  { return RAW_SHEET; }
function getFeedsSheetName_()        { return FEEDS_SHEET; }

/** ====== Theme Rules (UI) ====== */

/** Helper: get ThemeRules sheet + startRow (eliminates boilerplate in 4 functions). */
function getThemeRulesSheet_() {
  const sheetName = CONTROL_SHEET;
  const sh = getSpreadsheet_().getSheetByName(sheetName);
  if (!sh) throw new Error(`Sheet not found: "${sheetName}"`);
  return { sh, sheetName, startRow: THEME_RULES_START_ROW };
}

function normalizeThemeRuleKeywords_(value) {
  return String(value || "")
    .split(/[,;\n]+/g)
    .map(s => s.trim())
    .filter(Boolean)
    .join(", ");
}

function ui_getThemeRules() {
  try {
    const { sh, sheetName, startRow } = getThemeRulesSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < startRow) return { ok: true, rows: [], totalRows: 0, sheet: sheetName };

    const numCols = Math.max(5, sh.getLastColumn());
    const values = sh.getRange(startRow, 1, lastRow - startRow + 1, Math.min(numCols, 5)).getValues();
    const rows = values.reduce((acc, row, idx) => {
      const theme = String(row[0] || "").trim();
      const poi = String(row[1] || "").trim();
      const keywords = String(row[2] || "").trim();
      const active = row[3] === true || row[3] === 1 || String(row[3]).trim().toLowerCase() === "true";
      const excludeKeywords = String(row[4] || "").trim();
      if (theme || poi || keywords || active) {
        acc.push({ rowIndex: startRow + idx, theme, poi, keywords, active, excludeKeywords });
      }
      return acc;
    }, []);

    return { ok: true, rows, totalRows: lastRow - startRow + 1, sheet: sheetName };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_getThemeRuleDropdowns() {
  try {
    const { sh, startRow } = getThemeRulesSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < startRow) return { ok: true, themes: [], pois: [], themePois: {} };

    const values = sh.getRange(startRow, 1, lastRow - startRow + 1, 3).getValues();
    const themes = new Set(), pois = new Set(), themePois = {};
    values.forEach(row => {
      const t = String(row[0] || "").trim(), p = String(row[1] || "").trim();
      if (t) themes.add(t);
      if (p) pois.add(p);
      if (t && p) {
        if (!themePois[t]) themePois[t] = new Set();
        themePois[t].add(p);
      }
    });

    const themePoiLists = {};
    Object.keys(themePois).forEach(theme => {
      themePoiLists[theme] = [...themePois[theme]].sort();
    });

    return { ok: true, themes: [...themes].sort(), pois: [...pois].sort(), themePois: themePoiLists };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_saveThemeRules(payload) {
  try {
    const edits = payload?.edits || [];
    if (!Array.isArray(edits) || !edits.length) return { ok: true, saved: 0 };

    const { sh } = getThemeRulesSheet_();
    let saved = 0;
    edits.forEach(edit => {
      const rowIndex = Number(edit?.rowIndex);
      if (!rowIndex || rowIndex < 1) return;
      sh.getRange(rowIndex, 1, 1, 5).setValues([[
        String(edit?.theme || "").trim(),
        String(edit?.poi || "").trim(),
        normalizeThemeRuleKeywords_(edit?.keywords),
        edit?.active === true,
        normalizeThemeRuleKeywords_(edit?.excludeKeywords)
      ]]);
      sh.getRange(rowIndex, 4, 1, 1).insertCheckboxes();
      saved += 1;
    });
    return { ok: true, saved };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_addThemeRule() {
  try {
    const { sh, startRow } = getThemeRulesSheet_();

    sh.insertRowBefore(startRow);
    sh.getRange(startRow, 1, 1, 5).setValues([["", "", "", false, ""]]);
    sh.getRange(startRow, 4, 1, 1).insertCheckboxes();

    return {
      ok: true,
      row: {
        rowIndex: startRow,
        theme: "",
        poi: "",
        keywords: "",
        active: false,
        excludeKeywords: ""
      }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_createThemeRule(payload) {
  try {
    const { sh, startRow } = getThemeRulesSheet_();

    const theme = String(payload?.theme || "").trim();
    const poi = String(payload?.poi || "").trim();
    const keywords = normalizeThemeRuleKeywords_(payload?.keywords);
    const excludeKeywords = normalizeThemeRuleKeywords_(payload?.excludeKeywords);
    const active = payload?.active !== false;

    if (!theme) return { ok: false, message: "Theme is required." };
    if (!keywords) return { ok: false, message: "At least one include keyword is required." };

    sh.insertRowBefore(startRow);
    sh.getRange(startRow, 1, 1, 5).setValues([[theme, poi, keywords, active, excludeKeywords]]);
    sh.getRange(startRow, 4, 1, 1).insertCheckboxes();

    return {
      ok: true,
      row: {
        rowIndex: startRow,
        theme,
        poi,
        keywords,
        active,
        excludeKeywords
      }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/** Return theme distribution from Raw Articles for the ThemeRules overview panel. */
function ui_getThemeDistribution() {
  try {
    const sh = getSpreadsheet_().getSheetByName(RAW_SHEET);
    if (!sh) return { ok: true, distribution: [], total: 0 };

    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { ok: true, distribution: [], total: 0 };

    const headerRow = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const map = headerMap_(headerRow);
    const themeCol = map["theme"] || 0;
    if (!themeCol) return { ok: true, distribution: [], total: 0, note: "No 'Theme' column found" };

    const values = sh.getRange(2, themeCol, lastRow - 1, 1).getValues();
    const counts = {};
    let total = 0;
    values.forEach(row => {
      const t = String(row[0] || "").trim();
      if (!t) return;
      total++;
      var parts = t.split(/\s*\|\s*/);
      for (var i = 0; i < parts.length; i++) {
        var p = parts[i].trim();
        if (p) counts[p] = (counts[p] || 0) + 1;
      }
    });

    const distribution = Object.keys(counts)
      .map(k => ({ theme: k, count: counts[k], pct: total ? Math.round((counts[k] / total) * 100) : 0 }))
      .sort((a, b) => b.count - a.count);

    return { ok: true, distribution, total };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/** ====== RSS Feeds (simple UI, previously UI_Feeds.gs) ====== */

// Model used for AI suggestions is controlled via Script Properties (AI_PROVIDER / AI_MODEL)

/** Return feeds for UI list */
function ui_getFeeds_v1() {
  const sh = feeds_ensureSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const values = sh.getRange(2, 1, lastRow - 1, 4).getValues();
  const out = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const url = String(r[0] || "").trim();
    if (!url) continue;

    out.push({
      row: i + 2,
      url,
      active: r[1] === true,
      sourceName: String(r[2] || "").trim(),
      notes: String(r[3] || "").trim()
    });
  }
  return out;
}

/** Add a feed (deduped by normalized URL) */
function ui_addFeed_v1(feedUrl, sourceName, active, notes) {
  const sh = feeds_ensureSheet_();
  const url = String(feedUrl || "").trim();
  if (!url) throw new Error("Feed URL is required.");

  const normalized = normalizeLink_(url);
  if (!normalized) throw new Error("Invalid feed URL.");

  const existing = feeds_getExistingUrlSet_(sh);
  if (existing.has(normalized)) {
    return { ok: true, message: "Already exists (skipped).", url: normalized };
  }

  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 4).setValues([[
    url,
    active === true,
    String(sourceName || "").trim(),
    String(notes || "").trim()
  ]]);
  sh.getRange(row, 2, 1, 1).insertCheckboxes();

  return { ok: true, message: "Added.", url: normalized };
}

/** Toggle Active checkbox for a row */
function ui_setFeedActive_v1(row, isActive) {
  const sh = feeds_ensureSheet_();
  const r = Number(row);
  if (!r || r < 2) throw new Error("Invalid row.");
  sh.getRange(r, 2).setValue(isActive === true);
  return { ok: true };
}

/** Delete a feed row */
function ui_deleteFeed_v1(row) {
  const sh = feeds_ensureSheet_();
  const r = Number(row);
  if (!r || r < 2) throw new Error("Invalid row.");
  sh.deleteRow(r);
  return { ok: true };
}

/** ====== AI Settings ====== */

function ui_getAiSettings_v1() {
  const props = PropertiesService.getScriptProperties();
  const provider = String(props.getProperty("AI_PROVIDER") || "gemini").toLowerCase();
  const model = String(props.getProperty("AI_MODEL") || "");
  const textModel = String(props.getProperty("AI_TEXT_MODEL") || "");
  return { provider: provider === "openai" ? "openai" : "gemini", model, textModel };
}

function ui_setAiSettings_v1(provider, model, textModel) {
  const props = PropertiesService.getScriptProperties();
  const nextProvider = String(provider || "").toLowerCase() === "openai" ? "openai" : "gemini";
  const nextModel = String(model || "").trim();
  const nextTextModel = String(textModel || "").trim();
  props.setProperty("AI_PROVIDER", nextProvider);
  if (nextModel) props.setProperty("AI_MODEL", nextModel);
  else props.deleteProperty("AI_MODEL");
  if (nextTextModel) props.setProperty("AI_TEXT_MODEL", nextTextModel);
  else props.deleteProperty("AI_TEXT_MODEL");
  return { ok: true };
}

function ui_getPromptDebug_v1() {
  const prompts = [];

  function pushPrompt_(key, title, source, value) {
    const text = String(value || "").trim();
    if (!text) return;
    prompts.push({ key, title, source, text, chars: text.length });
  }

  if (typeof RAW_LLM_GUIDE_TEXT !== "undefined") {
    pushPrompt_("raw-llm-guide", "Raw article LLM guide", "RawLlmSearch.gs", RAW_LLM_GUIDE_TEXT);
  }
  if (typeof RAW_LLM_SCORE_ONLY_GUIDE_TEXT !== "undefined") {
    pushPrompt_("raw-llm-score-only", "Raw article score-only guide", "RawLlmSearch.gs", RAW_LLM_SCORE_ONLY_GUIDE_TEXT);
  }
  return {
    ok: true,
    prompts,
    generatedAt: new Date().toISOString()
  };
}

/** ====== Prompt Editor ====== */

var PROMPT_EDITOR_KEYS_ = [
  { key: "article-scoring",      propKey: "PROMPT_ARTICLE_SCORING",      title: "Article Scoring Guide",      defaultFn: function() { return typeof LLM_GUIDE_CORE !== "undefined" ? LLM_GUIDE_CORE : ""; } },
  { key: "report-summary",       propKey: "PROMPT_REPORT_SUMMARY",       title: "Newsletter Summary",      defaultFn: function() { return typeof DEFAULT_REPORT_SUMMARY_PROMPT !== "undefined" ? DEFAULT_REPORT_SUMMARY_PROMPT : ""; } },
];

function ui_getPrompts_v1() {
  var props = PropertiesService.getScriptProperties();
  var prompts = [];
  PROMPT_EDITOR_KEYS_.forEach(function(def) {
    var custom = (props.getProperty(def.propKey) || "").trim();
    var defaultText = def.defaultFn();
    var text = custom || defaultText;
    prompts.push({
      key: def.key,
      propKey: def.propKey,
      title: def.title,
      text: text,
      isCustom: !!custom,
      defaultText: defaultText,
      chars: text.length
    });
  });
  return { ok: true, prompts: prompts };
}

function ui_savePrompt_v1(payload) {
  var propKey = String(payload && payload.propKey || "").trim();
  var text = String(payload && payload.text || "").trim();
  if (!propKey) return { ok: false, message: "Missing property key." };
  var allowed = PROMPT_EDITOR_KEYS_.map(function(d) { return d.propKey; });
  if (allowed.indexOf(propKey) === -1) return { ok: false, message: "Invalid prompt key." };
  if (!text) return { ok: false, message: "Prompt text cannot be empty." };
  if (text.length > 9000) return { ok: false, message: "Prompt exceeds 9KB limit (" + text.length + " chars)." };
  PropertiesService.getScriptProperties().setProperty(propKey, text);
  return { ok: true, message: "Saved." };
}

function ui_resetPrompt_v1(payload) {
  var propKey = String(payload && payload.propKey || "").trim();
  var allowed = PROMPT_EDITOR_KEYS_.map(function(d) { return d.propKey; });
  if (!propKey || allowed.indexOf(propKey) === -1) return { ok: false, message: "Invalid prompt key." };
  PropertiesService.getScriptProperties().deleteProperty(propKey);
  return { ok: true, message: "Reset to default." };
}

/**
 * Gemini-assisted suggestion:
 * - paste homepage URL (or any text prompt)
 * - returns list of feed URLs (strings)
 */
function ui_geminiSuggestFeeds_v1(homepageOrPrompt) {
  const q = String(homepageOrPrompt || "").trim();
  if (!q) throw new Error("Please paste a homepage URL (or a short prompt).");

  // First try deterministic discovery if available
  let deterministic = [];
  if (typeof discoverFeedsFromHomepage_ === "function") {
    try { deterministic = discoverFeedsFromHomepage_(q) || []; } catch (e) {}
  }
  if (deterministic && deterministic.length) {
    return Array.from(new Set(deterministic)).slice(0, 10);
  }

  // Require AIService helper
  if (typeof aiGenerateText_ !== "function") {
    throw new Error("Missing aiGenerateText_(). Add/keep AIService.gs.");
  }

  const prompt =
`You are helping a user find RSS/Atom feed URLs for a news site.

Input: ${q}

Return ONLY JSON (no markdown, no commentary) in this exact shape:
{"feeds":[ "https://example.com/rss.xml", "..."]}

Rules:
- feeds must be valid absolute URLs (start with https://)
- include RSS or Atom feeds if possible
- if uncertain, include a Google News RSS query for the site domain:
  https://news.google.com/rss/search?q=site:DOMAIN&hl=en-SG&gl=SG&ceid=SG:en
- return at most 10 feeds.`;

  const text = aiGenerateText_(prompt, {
    model: getAiModel_(getAiProvider_(), null),
    temperature: 0.2,
    maxOutputTokens: 512,
    responseMimeType: "application/json",
    responseSchema: UI_FEEDS_RESPONSE_SCHEMA
  });

  const parsed = safeParseJsonObject_(text);
  const feeds = (parsed && Array.isArray(parsed.feeds)) ? parsed.feeds : [];

  // Clean + normalize + unique
  const cleaned = [];
  const seen = new Set();
  feeds.forEach(u => {
    const raw = String(u || "").trim();
    const n = normalizeLink_(raw);
    if (!n) return;
    if (seen.has(n)) return;
    seen.add(n);
    cleaned.push(raw);
  });

  return cleaned.slice(0, 10);
}

/** ====== Internals (prefixed to avoid collisions) ====== */

function feeds_ensureSheet_() {
  const ss = getSpreadsheet_(); // web-app safe
  const sheetName = getFeedsSheetName_();

  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);

  // Ensure headers exist
  const header = sh.getRange(1, 1, 1, 4).getValues()[0];
  const want = ["Feed URL", "Active?", "Source Name", "Notes"];
  const mismatch = want.some((v, i) => String(header[i] || "").trim() !== v);

  if (mismatch) {
    sh.getRange(1, 1, 1, 4).setValues([want]).setFontWeight("bold");
  }

  // Ensure checkboxes in col B
  const maxRows = Math.max(sh.getMaxRows(), 200);
  sh.getRange(2, 2, maxRows - 1, 1).insertCheckboxes();

  return sh;
}

function feeds_getExistingUrlSet_(sh) {
  const lastRow = sh.getLastRow();
  const set = new Set();
  if (lastRow < 2) return set;

  const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  vals.forEach(r => {
    const u = String(r[0] || "").trim();
    if (!u) return;
    const n = normalizeLink_(u);
    if (n) set.add(n);
  });
  return set;
}

/** ====== Raw Articles (previously UI_RawArticles) ====== */

/**
 * Existing endpoint (kept) — paged + query search.
 * FIXES: paage typo -> page
 */
function ui_getRawArticles_v4(opts) {
  try {
    opts = opts || {};
    const page = Math.max(1, Number(opts.page || 1));
    const pageSize = Math.max(1, Math.min(500, Number(opts.pageSize || 50)));
    const query = String(opts.query || "").trim().toLowerCase();

    const ss = getSpreadsheet_();
    const sheetName = getRawArticlesSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();

    if (lastRow < 1 || lastCol < 1) {
      return { ok: true, sheet: sheetName, page, pageSize, totalRows: 0, filteredRows: 0, headers: [], rows: [] };
    }

    // strings only
    const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0]
      .map(s => String(s || "").trim());

    if (lastRow < 2) {
      return { ok: true, sheet: sheetName, page, pageSize, totalRows: 0, filteredRows: 0, headers, rows: [] };
    }

    // strings only
    const dataAll = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues()
      .map(r => r.map(c => String(c || "")));

    // remove fully empty rows
    const data = dataAll.filter(r => r.some(c => c.trim() !== ""));
    const totalRows = data.length;

    let filtered = data;
    if (query) {
      filtered = data.filter(r => r.join(" | ").toLowerCase().includes(query));
    }

    const filteredRows = filtered.length;
    const maxPage = Math.max(1, Math.ceil(filteredRows / pageSize));
    const safePage = Math.min(page, maxPage); // ✅ FIXED
    const start = (safePage - 1) * pageSize;

    return {
      ok: true,
      sheet: sheetName,
      page: safePage,
      pageSize,
      totalRows,
      filteredRows,
      headers,
      rows: filtered.slice(start, start + pageSize)
    };

  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/** Add a custom article by URL. Fetches metadata and writes to Raw Articles sheet. */
function ui_addCustomArticle_v1(opts) {
  try {
    const url = String(opts?.url || "").trim();
    if (!url) return { ok: false, message: "URL is required." };

    const normalized = normalizeLink_(url);
    if (!normalized) return { ok: false, message: "Invalid URL." };

    // Check for duplicates
    const existingLinks = repo_getRawArticleLinks_();
    const isDup = existingLinks.some(l => normalizeLink_(l) === normalized);
    if (isDup) return { ok: false, message: "This article already exists." };

    // Fetch article metadata
    let meta = {};
    try {
      if (typeof fetchArticleMeta_ === "function") {
        meta = fetchArticleMeta_(url);
      }
    } catch (e) {
      // If fetch fails, use URL as fallback title
      meta = { title: "", url: url };
    }

    const title = String(meta.title || url).trim();
    const now = new Date();
    const dateStr = now.toUTCString();
    const source = "Custom";
    const theme = String(opts?.theme || "").trim();
    const poi = String(opts?.poi || "").trim();
    const keywords = String(opts?.keywords || "").trim();

    const row = [title, normalized, dateStr, source, theme, poi, keywords];
    repo_appendRawArticles_([row]);

    return {
      ok: true,
      message: "Custom article added.",
      article: { title, link: normalized, date: dateStr, source, theme, poi, keywords }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Toggle carry-over flag on one or more articles.
 * payload: { rows: [{id: <rowNo>, carryOver: <bool>}] }
 */
function ui_setArticleCarryOver_v1(payload) {
  try {
    var edits = (payload && payload.rows) || [];
    if (!edits.length) return { ok: false, message: "No rows specified." };

    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(getRawArticlesSheetName_());
    if (!sh) return { ok: false, message: "Raw Articles sheet not found." };

    var lastCol = Math.max(8, sh.getLastColumn());
    var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var hmap = headerMap_(headers);
    var coCol = hmap["carry over"] || hmap["carryover"] || 0;

    // If the column doesn't exist yet, add it
    if (!coCol) {
      coCol = lastCol + 1;
      sh.getRange(1, coCol).setValue("Carry Over");
    }

    edits.forEach(function(edit) {
      var rowNo = Number(edit.id || 0);
      if (rowNo < 2) return;
      sh.getRange(rowNo, coCol).setValue(edit.carryOver ? "TRUE" : "");
    });

    return { ok: true, updated: edits.length };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * NEW endpoint for revamped UI:
 * - returns rows as objects (title/link/date/source/theme/poi/keywords)
 * - returns facets (themes/pois/sources/keywords) with counts
 * - supports your UI to do multi-filter + sort locally
 */
function ui_maybePruneRawArticlesByRetention_() {
  try {
    var days = (typeof INGEST_PRUNE_DAYS !== "undefined" && INGEST_PRUNE_DAYS) ? Number(INGEST_PRUNE_DAYS) : 14;
    if (!isFinite(days) || days <= 0) days = 14;
    days = Math.max(1, Math.round(days));

    var props = PropertiesService.getScriptProperties();
    var key = "RAW_ARTICLES_RETENTION_LAST_PRUNE_MS";
    var now = Date.now();
    var lastMs = Number(props.getProperty(key) || 0);
    var minIntervalMs = 60 * 60 * 1000; // at most once per hour

    if (lastMs && (now - lastMs) < minIntervalMs) {
      return { ok: true, skipped: true, maxAgeDays: days };
    }

    var stats = repo_pruneRawArticlesByAge_(days) || { removed: 0, kept: 0 };
    stats.maxAgeDays = days;
    props.setProperty(key, String(now));
    return { ok: true, skipped: false, prune: stats, maxAgeDays: days };
  } catch (err) {
    return { ok: false, message: err && err.message ? err.message : String(err) };
  }
}

function ui_getRawArticles_bootstrap_v1() {
  try {
    ui_maybePruneRawArticlesByRetention_();

    const ss = getSpreadsheet_();
    const sheetName = getRawArticlesSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();

    if (lastRow < 2 || lastCol < 1) {
      return {
        ok: true,
        sheet: sheetName,
        meta: { total: 0 },
        facets: { themes: [], pois: [], sources: [], keywords: [] },
        rows: [],
        demoMode: isDemoMode_()
      };
    }

    const range = sh.getRange(1, 1, lastRow, lastCol);
    const display = range.getDisplayValues().map(r => r.map(c => String(c || "").trim()));

    const headers = display[0];

    const norm = (s) =>
      String(s || "").trim().toLowerCase()
        .replace(/\s+/g, " ")
        .replace(/[_\-]+/g, " ")
        .replace(/[^\w\s]/g, "");

    const headerMap = {};
    headers.forEach((h, i) => { const k = norm(h); if (k) headerMap[k] = i; });

    const findCol = (aliases) => {
      for (const a of aliases) {
        const k = norm(a);
        if (k in headerMap) return headerMap[k];
      }
      return -1;
    };

    const idx = {
      title:    findCol(["title"]),
      link:     findCol(["link", "url"]),
      date:     findCol(["date", "published", "published date"]),
      source:   findCol(["source"]),
      theme:    findCol(["theme"]),
      poi:      findCol(["point of interest", "poi", "point_of_interest"]),
      keywords: findCol(["matching keywords", "keywords", "matching_keyword"]),
      carryOver: findCol(["carry over", "carryover", "carry_over"]),
      llmScore: findCol(["llm score", "llm_score"]),
      llmRecommendation: findCol(["llm recommendation", "llm_recommendation", "publish recommendation", "publish_recommendation"]),
      llmSummary: findCol(["llm summary", "llm_summary"]),
      llmReasons: findCol(["llm reasons", "llm_reasons", "score reasons", "score_reasons"])
    };

    const hasArticleIdentity = (row) => {
      const title = (idx.title >= 0) ? String(row[idx.title] || "").trim() : "";
      const link = (idx.link >= 0) ? String(row[idx.link] || "").trim() : "";
      return !!(title || link);
    };

    const data = display.slice(1)
      .map((r, idxRow) => ({ rowNo: idxRow + 2, row: r }))
      .filter((entry) => hasArticleIdentity(entry.row));

    const llmEntriesRaw = (typeof raw_readLlmRankSheet_ === "function") ? raw_readLlmRankSheet_() : [];
    const llmEntries = Array.isArray(llmEntriesRaw)
      ? llmEntriesRaw
      : (Array.isArray(llmEntriesRaw?.results) ? llmEntriesRaw.results : []);
    const llmByLink = new Map();

    llmEntries.forEach((item) => {
      const linkNorm = normalizeLink_(item?.url || item?.link);
      if (linkNorm) llmByLink.set(linkNorm, item?.llm || {});
    });

    const inc = (obj, key) => { if (!key) return; obj[key] = (obj[key] || 0) + 1; };
    const splitMulti = (s) => String(s || "")
      .split(/[|,;\n]/g)
      .map(x => String(x || "").trim())
      .filter(Boolean);

    const themeCounts = {};
    const poiCounts = {};
    const sourceCounts = {};
    const keywordCounts = {};

    const splitKeywords = (s) => String(s || "")
      .split(/[,;|]/g)
      .map(x => String(x || "").trim().toLowerCase())
      .filter(Boolean);

    const parseDateMs = (s) => {
      // your sheet sometimes wraps lines (e.g. "Tue, 20 Jan...\n2026 ... GMT")
      const cleaned = String(s || "").replace(/\s+/g, " ").trim();
      const t = Date.parse(cleaned);
      return isNaN(t) ? 0 : t;
    };

    const rows = data.map((entry) => {
      const r = entry.row;
      const rowNo = Number(entry.rowNo || 0);
      const title = (idx.title >= 0) ? r[idx.title] : "";
      const link  = (idx.link  >= 0) ? r[idx.link]  : "";
      const dateS = (idx.date  >= 0) ? r[idx.date]  : "";
      const source= (idx.source>= 0) ? r[idx.source]: "";
      const theme = (idx.theme >= 0) ? r[idx.theme] : "";
      const poi   = (idx.poi   >= 0) ? r[idx.poi]   : "";
      const kwS   = (idx.keywords>=0) ? r[idx.keywords] : "";

      const llmScoreCell = (idx.llmScore >= 0) ? r[idx.llmScore] : "";
      const llmRecommendationCell = (idx.llmRecommendation >= 0) ? r[idx.llmRecommendation] : "";
      const llmSummaryCell = (idx.llmSummary >= 0) ? r[idx.llmSummary] : "";
      const llmReasonsCell = (idx.llmReasons >= 0) ? r[idx.llmReasons] : "";
      const llmScoreSheet = Number(llmScoreCell);
      const llmScoreSheetSafe = Number.isFinite(llmScoreSheet) ? llmScoreSheet : null;
      const llmRecommendationSheet = String(llmRecommendationCell || "").trim();
      const llmSummarySheet = String(llmSummaryCell || "").trim();
      const llmReasonsSheet = String(llmReasonsCell || "")
        .split(/[|\n•;]/g)
        .map((x) => String(x || "").trim())
        .filter(Boolean);

      const linkNorm = normalizeLink_(link);
      let llm = linkNorm ? llmByLink.get(linkNorm) : null;
      llm = llm || {};
      const llmScoreRaw = Number(llm.final_score);
      const llmScoreCache = Number.isFinite(llmScoreRaw) ? llmScoreRaw : null;
      const llmRecommendationCache = String(llm.publish_recommendation || llm.recommendation || "").trim();
      const llmSummaryCache = String(llm.summary || "").trim();
      const llmReasonsCache = Array.isArray(llm.score_reasons)
        ? llm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean)
        : [];

      const llmScore = (llmScoreSheetSafe != null) ? llmScoreSheetSafe : llmScoreCache;
      const llmRecommendation = llmRecommendationSheet || llmRecommendationCache;
      const llmSummary = llmSummarySheet || llmSummaryCache;
      const llmReasons = llmReasonsSheet.length ? llmReasonsSheet : llmReasonsCache;
      const llmRecommended = isLlmRecommended_({ publish_recommendation: llmRecommendation, recommendation: llmRecommendation });

      const kwList = splitKeywords(kwS);
      const themeList = splitMulti(theme);
      const poiList = splitMulti(poi);

      (themeList.length ? themeList : [theme]).forEach(t => inc(themeCounts, t));
      (poiList.length ? poiList : [poi]).forEach(p => inc(poiCounts, p));
      inc(sourceCounts, source);
      kwList.forEach(k => inc(keywordCounts, k));

      const isCustom = source.toLowerCase() === "custom";

      const carryOverRaw = (idx.carryOver >= 0) ? r[idx.carryOver] : "";
      const carryOver = carryOverRaw === true || carryOverRaw === "TRUE" || String(carryOverRaw).trim().toLowerCase() === "true";

      return {
        id: rowNo,
        title,
        link,
        dateDisplay: dateS,
        dateMs: parseDateMs(dateS),
        source,
        theme,
        themeList,
        poi,
        poiList,
        keywords: kwS,
        keywordsList: kwList,
        llmScore,
        llmRecommendation,
        llmRecommended,
        llmSummary,
        llmReasons,
        isCustom,
        carryOver,
        searchText: (title + " " + link + " " + source + " " + theme + " " + poi + " " + kwS + " " + llmRecommendation + " " + llmSummary + " " + llmReasons.join(" ") + (carryOver ? " carryover" : "")).toLowerCase()
      };
    });

    const toFacet = (countsObj) => Object.keys(countsObj)
      .map(k => ({ value: k, count: countsObj[k] }))
      .sort((a, b) => (b.count - a.count) || a.value.localeCompare(b.value));

    return {
      ok: true,
      sheet: sheetName,
      meta: { total: rows.length },
      facets: {
        themes: toFacet(themeCounts),
        pois: toFacet(poiCounts),
        sources: toFacet(sourceCounts),
        keywords: toFacet(keywordCounts)
      },
      rows,
      demoMode: isDemoMode_()
    };

  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/** ====== RSS Feeds (table UI, previously UI_ThemeRules) ====== */

/*********************************
 * UI_RSSFeeds.gs — RSS Feeds UI API (collision-safe)
 * Sheet starts at row RSS_FEEDS_START_ROW, columns A:E by default:
 *   A: Source
 *   B: Feed URL
 *   C: Tags / Theme (optional)
 *   D: Notes (optional)
 *   E: Active (checkbox)
 *********************************/

// Fallbacks (won’t error if you haven’t defined constants elsewhere)
// Renamed to reduce collision risk across files
// RSS Feeds UI config — delegates to Config.gs constants where possible
function rss_getRssFeedsSheetName_() { return FEEDS_SHEET; }
function rss_getRssFeedsStartRow_()  { return 2; }
function rss_getRssFeedsCols_()      { return 5; }
function rss_getFeedsHeaderRow_(startRow) { return (Number(startRow || 1) > 1) ? Number(startRow) - 1 : 1; }
function rss_buildFeedColumnMap_(header) {
  const map = {};
  const labels = {
    source: ["source", "source name"],
    url: ["feed url", "url", "rss url"],
    tags: ["tags", "tag", "theme", "themes"],
    notes: ["notes", "note"],
    active: ["active", "active", "enabled", "status"]
  };

  header.forEach((cell, idx) => {
    const key = repo_normalizeFeedHeader_(cell);
    if (!key) return;
    Object.keys(labels).forEach(field => {
      if (map[field]) return;
      if (labels[field].includes(key)) {
        map[field] = idx + 1;
      }
    });
  });

  return {
    map,
    matches: Object.values(map).filter(Boolean).length
  };
}

function rss_guessFeedColumnMap_(rowValues, totalCols) {
  const cols = Math.max(4, Number(totalCols) || 0);
  const values = rowValues || [];
  const looksLikeUrl = (val) => /^https?:\/\//i.test(String(val || "").trim());
  const looksLikeBool = (val) => {
    if (val === true || val === false) return true;
    const s = String(val || "").trim().toLowerCase();
    return s === "true" || s === "false";
  };

  if (looksLikeUrl(values[0]) && looksLikeBool(values[1])) {
    return {
      url: 1,
      active: 2,
      source: cols >= 3 ? 3 : undefined,
      notes: cols >= 4 ? 4 : undefined,
      tags: cols >= 5 ? 5 : undefined
    };
  }

  return null;
}

function rss_getFeedColumnMap_(sh, startRow) {
  const headerRow = rss_getFeedsHeaderRow_(startRow);
  const lastCol = Math.max(5, sh.getLastColumn());
  const header = sh.getRange(headerRow, 1, 1, lastCol).getValues()[0] || [];
  const headerMap = rss_buildFeedColumnMap_(header);

  let best = headerMap;
  let bestHeader = header;

  if (Number(startRow) !== headerRow) {
    const altHeader = sh.getRange(startRow, 1, 1, lastCol).getValues()[0] || [];
    const altMap = rss_buildFeedColumnMap_(altHeader);
    if (altMap.matches > best.matches) {
      best = altMap;
      bestHeader = altHeader;
    }
  }

  if (!best.matches) {
    const sampleRow = sh.getRange(startRow, 1, 1, lastCol).getValues()[0] || [];
    const guessed = rss_guessFeedColumnMap_(sampleRow, lastCol);
    if (guessed) return guessed;
    return {
      source: 1,
      url: 2,
      tags: 3,
      notes: 4,
      active: 5
    };
  }

  if (!best.map.active && bestHeader.length >= 5) {
    best.map.active = 5;
  }

  return best.map;
}

function rss_getFeedMaxCol_(map) {
  const cols = Object.values(map).filter(Boolean);
  return cols.length ? Math.max(...cols) : 5;
}

function rss_trimFeedText_(value) {
  return String(value || "").trim();
}

function rss_joinFeedNotes_(baseNotes, suffix) {
  const base = rss_trimFeedText_(baseNotes);
  const extra = rss_trimFeedText_(suffix);
  if (!base) return extra;
  if (!extra) return base;
  return `${base} | ${extra}`;
}

function rss_loadExistingFeedUrlSet_(sh, startRow, columnMap) {
  const lastRow = sh.getLastRow();
  if (lastRow < startRow || !columnMap.url) return new Set();

  const values = sh.getRange(startRow, columnMap.url, lastRow - startRow + 1, 1).getValues();
  const set = new Set();
  values.forEach(row => {
    const url = rss_trimFeedText_(row[0]);
    const normalized = url ? normalizeLink_(url) : "";
    if (normalized) set.add(normalized);
  });
  return set;
}

function rss_buildFeedSheetRow_(feed, maxCol, columnMap) {
  const row = new Array(maxCol).fill("");
  if (columnMap.source) row[columnMap.source - 1] = rss_trimFeedText_(feed.source);
  if (columnMap.url) row[columnMap.url - 1] = rss_trimFeedText_(feed.url);
  if (columnMap.tags) row[columnMap.tags - 1] = rss_trimFeedText_(feed.tags);
  if (columnMap.notes) row[columnMap.notes - 1] = rss_trimFeedText_(feed.notes);
  if (columnMap.active) row[columnMap.active - 1] = feed.active !== false;
  return row;
}

function rss_appendFeedObjects_(sh, feedItems) {
  const startRow = rss_getRssFeedsStartRow_();
  const columnMap = rss_getFeedColumnMap_(sh, startRow);
  const maxCol = Math.max(rss_getFeedMaxCol_(columnMap) || rss_getRssFeedsCols_(), rss_getRssFeedsCols_());
  const existing = rss_loadExistingFeedUrlSet_(sh, startRow, columnMap);

  const rows = [];
  const createdRows = [];
  let skipped = 0;

  (Array.isArray(feedItems) ? feedItems : []).forEach(item => {
    const url = rss_trimFeedText_(item && item.url);
    const normalized = url ? normalizeLink_(url) : "";
    if (!normalized || existing.has(normalized)) {
      skipped += 1;
      return;
    }

    existing.add(normalized);
    const source = rss_trimFeedText_((item && (item.source || item.sourceName)) || deriveSourceName_(url));
    const tags = rss_trimFeedText_(item && item.tags);
    const notes = rss_trimFeedText_(item && item.notes);
    const active = !(item && item.active === false);

    rows.push(rss_buildFeedSheetRow_({ source, url, tags, notes, active }, maxCol, columnMap));
    createdRows.push({ source, url, tags, notes, active });
  });

  if (!rows.length) return { ok: true, added: 0, skipped, rows: [] };

  const lastRow = Math.max(sh.getLastRow(), startRow - 1);
  const firstNewRow = lastRow + 1;
  if (sh.getLastRow() >= startRow) {
    const template = sh.getRange(startRow, 1, 1, maxCol);
    const dest = sh.getRange(firstNewRow, 1, rows.length, maxCol);
    template.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    template.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  }

  sh.getRange(firstNewRow, 1, rows.length, maxCol).setValues(rows);
  if (columnMap.active) {
    sh.getRange(firstNewRow, columnMap.active, rows.length, 1).insertCheckboxes();
  }

  return {
    ok: true,
    added: rows.length,
    skipped,
    rows: createdRows.map((row, idx) => Object.assign({ rowIndex: firstNewRow + idx }, row))
  };
}

function rss_rowMatchesQuery_(vals, qLower) {
  if (!qLower) return true;
  return vals.some(v => String(v ?? "").toLowerCase().includes(qLower));
}

/**
 * GET RSS Feeds (paged + search)
 * params: { page: 1.., pageSize: 10/25/50/100, q: "search" }
 */
function ui_getRssFeeds(params) {
  try {
    params = params || {};
    const q = String(params.q || "").trim();
    const qLower = q.toLowerCase();

    const pageSize = clampInt_(params.pageSize || 50, 1, 500);
    const page = clampInt_(params.page || 1, 1, 999999);

    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const startRow = rss_getRssFeedsStartRow_();
    const lastRow = sh.getLastRow();
    if (lastRow < startRow) {
      return { ok: true, sheet: sheetName, page, pageSize, totalRows: 0, totalMatches: 0, rows: [] };
    }

    const columnMap = rss_getFeedColumnMap_(sh, startRow);
    const cols = rss_getFeedMaxCol_(columnMap) || rss_getRssFeedsCols_();
    const height = lastRow - startRow + 1;

    const values = sh.getRange(startRow, 1, height, cols).getValues();

    // Build row objects + filter blanks
    const allRows = values
      .map((r, idx) => {
        const activeRaw = columnMap.active ? r[columnMap.active - 1] : false;
        const active =
          activeRaw === true ||
          activeRaw === 1 ||
          String(activeRaw).trim().toLowerCase() === "true";

        return {
          rowIndex: startRow + idx,
          source: columnMap.source ? String(r[columnMap.source - 1] || "").trim() : "",
          url: columnMap.url ? String(r[columnMap.url - 1] || "").trim() : "",
          tags: columnMap.tags ? String(r[columnMap.tags - 1] || "").trim() : "",
          notes: columnMap.notes ? String(r[columnMap.notes - 1] || "").trim() : "",
          active
        };
      })
      .filter(r => r.source || r.url || r.tags || r.notes);

    // Search filter
    const filtered = allRows.filter(r =>
      rss_rowMatchesQuery_([r.source, r.url, r.tags, r.notes, r.active], qLower)
    );

    const totalMatches = filtered.length;

    // Sort by source name then URL (server-side so group boundaries never split across pages)
    filtered.sort((a, b) => {
      const s = (a.source || "").toLowerCase().localeCompare((b.source || "").toLowerCase());
      return s !== 0 ? s : (a.url || "").localeCompare(b.url || "");
    });

    // Paging
    const startIdx = (page - 1) * pageSize;
    const pageRows = filtered.slice(startIdx, startIdx + pageSize);

    return {
      ok: true,
      sheet: sheetName,
      page,
      pageSize,
      totalRows: allRows.length,
      totalMatches,
      rows: pageRows
    };

  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

/**
 * SAVE edits
 * payload: { edits: [{rowIndex, source, url, tags, notes, active}] }
 */
function ui_saveRssFeeds(payload) {
  try {
    payload = payload || {};
    const edits = Array.isArray(payload.edits) ? payload.edits : [];
    if (!edits.length) return { ok: true, saved: 0 };

    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const startRow = rss_getRssFeedsStartRow_();
    const columnMap = rss_getFeedColumnMap_(sh, startRow);

    edits.forEach(e => {
      const rowIndex = Number(e.rowIndex);
      if (!rowIndex || rowIndex < startRow) return;

      if (columnMap.source) sh.getRange(rowIndex, columnMap.source).setValue(String(e.source || "").trim());
      if (columnMap.url) sh.getRange(rowIndex, columnMap.url).setValue(String(e.url || "").trim());
      if (columnMap.tags) sh.getRange(rowIndex, columnMap.tags).setValue(String(e.tags || "").trim());
      if (columnMap.notes) sh.getRange(rowIndex, columnMap.notes).setValue(String(e.notes || "").trim());
      if (columnMap.active) {
        const cell = sh.getRange(rowIndex, columnMap.active);
        cell.setValue(e.active === true);
        cell.insertCheckboxes();
      }
    });

    return { ok: true, saved: edits.length };
  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

/**
 * ADD new RSS feed row (copies formatting + data validation from template row)
 */
function ui_addRssFeed() {
  try {
    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const startRow = rss_getRssFeedsStartRow_();
    const columnMap = rss_getFeedColumnMap_(sh, startRow);
    const maxCol = rss_getFeedMaxCol_(columnMap) || rss_getRssFeedsCols_();
    const lastRow = Math.max(sh.getLastRow(), startRow - 1);

    sh.insertRowAfter(lastRow);
    const newRow = lastRow + 1;

    const template = sh.getRange(startRow, 1, 1, maxCol);
    const dest = sh.getRange(newRow, 1, 1, maxCol);

    template.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    template.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);

    dest.clearContent();
    if (columnMap.active) {
      const cell = sh.getRange(newRow, columnMap.active);
      cell.setValue(true);
      cell.insertCheckboxes();
    }

    return {
      ok: true,
      row: { rowIndex: newRow, source: "", url: "", tags: "", notes: "", active: true }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

/**
 * CREATE a single RSS feed directly from a known feed URL.
 * payload: { url, sourceName?, tags?, notes?, active? }
 */
function ui_createRssFeed(payload) {
  try {
    payload = payload || {};
    const url = rss_trimFeedText_(payload.url);
    if (!url) return { ok: false, message: "Missing RSS feed URL." };
    try { new URL(url); } catch (e) { return { ok: false, message: "Invalid RSS feed URL." }; }

    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const appendResult = rss_appendFeedObjects_(sh, [{
      url,
      source: rss_trimFeedText_(payload.sourceName),
      tags: rss_trimFeedText_(payload.tags),
      notes: rss_trimFeedText_(payload.notes),
      active: payload.active !== false
    }]);

    return {
      ok: true,
      added: appendResult.added,
      skipped: appendResult.skipped,
      row: appendResult.rows[0] || null
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

/**
 * CREATE RSS feeds from a homepage URL
 * payload: { url: "https://site.com", sourceName?: "BBC", tags?: "policy", notes?: "watch", active?: true }
 */
function ui_createRssFeedFromUrl(payload) {
  try {
    payload = payload || {};
    const url = String(payload.url || "").trim();
    if (!url) return { ok: false, message: "Missing URL." };
    try { new URL(url); } catch (e) { return { ok: false, message: "Invalid website URL." }; }

    const providedSource = String(payload.sourceName || "").trim();
    const tags = rss_trimFeedText_(payload.tags);
    const notes = rss_trimFeedText_(payload.notes);
    const active = payload.active !== false;

    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const feedsSh = ss.getSheetByName(sheetName);
    if (!feedsSh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    let html = "";
    let warning = "";
    let usedFallback = false;
    try {
      html = fetchHtml_(url);
    } catch (e) {
      warning = `Homepage fetch failed (${e.message || e}). Using Google News fallback.`;
    }

    let finalFeeds = [];
    if (html) {
      const candidates = extractFeedCandidatesFromHtml_(url, html);

      let geminiSuggestions = [];
      try {
        geminiSuggestions = geminiSuggestFeeds_(url, html, candidates);
      } catch (e) {
        geminiSuggestions = [];
      }

      const combined = dedupeList_([].concat(candidates, geminiSuggestions));

      if (typeof VERIFY_FEED_FETCH !== "undefined" && VERIFY_FEED_FETCH) {
        finalFeeds = combined
          .filter(u => looksLikeFeedUrl_(u))
          .filter(u => verifyFeedUrl_(u));
      } else {
        finalFeeds = combined.filter(u => looksLikeFeedUrl_(u));
      }
    }

    if (!finalFeeds.length) {
      usedFallback = true;
      finalFeeds = [buildGoogleNewsSiteRss_(url)];
      if (!warning) warning = "No RSS endpoints found. Added a Google News fallback feed instead.";
    }

    const sourceName = providedSource || deriveSourceName_(url);
    const noteSuffix = usedFallback ? "Google News fallback" : "auto-discovered";
    const appendResult = rss_appendFeedObjects_(feedsSh, finalFeeds.map(feedUrl => ({
      url: feedUrl,
      source: sourceName,
      tags,
      notes: rss_joinFeedNotes_(notes, noteSuffix),
      active
    })));

    return {
      ok: true,
      addedCount: appendResult.added,
      skippedCount: appendResult.skipped,
      added: appendResult.rows.map(r => r.url),
      rows: appendResult.rows,
      feeds: finalFeeds,
      sourceName,
      warning,
      usedFallback
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

/**
 * Suggest sitemap and keyword-based Google News RSS URLs for currently active feed domains.
 * payload: { keywords?: "workforce, labor market, AI jobs" }
 */
function ui_getSitemapSuggestionsForExistingFeeds(payload) {
  try {
    payload = payload || {};
    const keywordList = rss_parseKeywordList_(payload.keywords);
    const sourceQueryRaw = String(payload.sourceQuery || "").trim();
    const sourceQuery = sourceQueryRaw.toLowerCase();
    const verifySitemaps = payload.verifySitemaps !== false;
    const activeFeeds = repo_getActiveFeeds_();

    const domainMeta = new Map();

    activeFeeds.forEach(feed => {
      const sourceName = String(feed && feed.sourceName || "").trim();
      const domain = rss_extractDomainFromUrl_(feed && feed.url);
      if (!domain) return;

      if (sourceQuery) {
        const blob = (sourceName + " " + domain).toLowerCase();
        if (!blob.includes(sourceQuery)) return;
      }

      if (!domainMeta.has(domain)) {
        domainMeta.set(domain, {
          domain: domain,
          sources: new Set()
        });
      }
      if (sourceName) domainMeta.get(domain).sources.add(sourceName);
    });

    const domains = Array.from(domainMeta.values()).map(x => x.domain);

    const rows = domains.map(domain => {
      const candidates = rss_buildSitemapCandidatesForDomain_(domain);
      const verified = verifySitemaps
        ? candidates.filter(u => rss_verifySitemapUrl_(u))
        : candidates;

      const sources = Array.from((domainMeta.get(domain) && domainMeta.get(domain).sources) || []).sort();

      return {
        domain,
        sources,
        sitemaps: verified,
        sitemapCandidates: candidates,
        keywordFeeds: rss_buildKeywordSearchFeedsForDomain_(domain, keywordList)
      };
    });

    const withVerified = rows.filter(r => Array.isArray(r.sitemaps) && r.sitemaps.length > 0).length;

    return {
      ok: true,
      keywords: keywordList,
      sourceQuery: sourceQueryRaw,
      domains: rows,
      totalDomains: rows.length,
      domainsWithVerifiedSitemaps: withVerified,
      totalActiveFeeds: activeFeeds.length,
      verifySitemaps: verifySitemaps
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err), stack: err?.stack || "" };
  }
}

function rss_parseKeywordList_(raw) {
  return String(raw || "")
    .split(/[\n,;|]/g)
    .map(x => String(x || "").trim())
    .filter(Boolean)
    .slice(0, 20);
}

function rss_extractDomainFromUrl_(url) {
  try {
    const host = new URL(String(url || "").trim()).hostname.toLowerCase().replace(/^www\./, "");
    return host || "";
  } catch (e) {
    return "";
  }
}

function rss_buildSitemapCandidatesForDomain_(domain) {
  if (!domain) return [];
  return [
    `https://${domain}/sitemap.xml`,
    `https://${domain}/sitemap_index.xml`,
    `https://${domain}/news-sitemap.xml`,
    `https://${domain}/sitemap_news.xml`,
    `https://${domain}/sitemap-news.xml`,
    `https://${domain}/sitemaps/news.xml`,
    `https://${domain}/sitemaps/sitemap-news.xml`
  ];
}

function rss_buildKeywordSearchFeedsForDomain_(domain, keywords) {
  if (!domain) return [];
  const list = Array.isArray(keywords) ? keywords.filter(Boolean) : [];
  if (!list.length) {
    return [rss_buildGoogleNewsSearchFeed_(`site:${domain}`)];
  }
  return list.map(k => rss_buildGoogleNewsSearchFeed_(`site:${domain} ${k}`));
}


function rss_verifySitemapUrl_(url) {
  try {
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { "User-Agent": "Mozilla/5.0", "Accept": "application/xml,text/xml,*/*" }
    });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) return false;

    const txt = String(res.getContentText() || "").trim().slice(0, 1200).toLowerCase();
    return txt.includes("<urlset") || txt.includes("<sitemapindex") || txt.includes("<news:news");
  } catch (e) {
    return false;
  }
}

function rss_buildGoogleNewsSearchFeed_(query) {
  return (
    "https://news.google.com/rss/search" +
    "?q=" + encodeURIComponent(String(query || "").trim()) +
    "&hl=en-SG&gl=SG&ceid=SG:en"
  );
}

/** ====== RSS Feeds — Delete / Test / Bulk helpers ====== */

/**
 * DELETE a single RSS feed row.
 * payload: { rowIndex: number }
 */
function ui_deleteRssFeed(payload) {
  try {
    payload = payload || {};
    const rowIndex = Number(payload.rowIndex);
    const startRow = rss_getRssFeedsStartRow_();
    if (!rowIndex || rowIndex < startRow) return { ok: false, message: "Invalid rowIndex." };

    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(rss_getRssFeedsSheetName_());
    if (!sh) return { ok: false, message: `Sheet not found: "${rss_getRssFeedsSheetName_()}"` };

    sh.deleteRow(rowIndex);
    return { ok: true, deleted: rowIndex };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * DELETE multiple RSS feed rows in a single call (batch).
 * Deletes in descending row order so earlier deletes don't shift later indices.
 * payload: { rowIndices: number[] }
 */
function ui_deleteRssFeeds(payload) {
  try {
    payload = payload || {};
    const startRow = rss_getRssFeedsStartRow_();
    const rowIndices = (Array.isArray(payload.rowIndices) ? payload.rowIndices : [])
      .map(Number)
      .filter(n => !isNaN(n) && n >= startRow)
      .sort((a, b) => b - a); // descending — deleting from bottom up avoids row-shift bugs

    if (!rowIndices.length) return { ok: true, deleted: 0 };

    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(rss_getRssFeedsSheetName_());
    if (!sh) return { ok: false, message: `Sheet not found: "${rss_getRssFeedsSheetName_()}"` };

    rowIndices.forEach(idx => sh.deleteRow(idx));
    return { ok: true, deleted: rowIndices.length };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * TEST a single RSS feed URL — checks reachability and whether it returns valid RSS/Atom.
 * payload: { url: string }
 * Returns: { ok, live, httpCode?, itemCount?, latestDate?, error? }
 */
function ui_testRssFeed(payload) {
  try {
    payload = payload || {};
    const url = String(payload.url || "").trim();
    if (!url) return { ok: false, message: "Missing URL." };

    let res;
    try {
      res = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        followRedirects: true,
        headers: {
          "User-Agent": "Mozilla/5.0",
          "Accept": "application/rss+xml,application/xml,text/xml,*/*"
        }
      });
    } catch (e) {
      return { ok: true, live: false, error: String(e.message || e) };
    }

    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      return { ok: true, live: false, httpCode: code, error: `HTTP ${code}` };
    }

    const txt = (res.getContentText() || "").trim();
    const snippet = txt.slice(0, 3000).toLowerCase();
    const isRss =
      snippet.includes("<rss") ||
      snippet.includes("<feed") ||
      snippet.includes("<channel") ||
      snippet.includes("<rdf:rdf");

    if (!isRss) {
      return { ok: true, live: false, httpCode: code, error: "Not a valid RSS/Atom feed." };
    }

    const itemCount =
      (txt.match(/<item[\s>]/gi) || []).length +
      (txt.match(/<entry[\s>]/gi) || []).length;

    // Extract the most recent publish date across all items
    const dateRe = /<(?:pubDate|updated|dc:date)[^>]*>([^<]+)<\/(?:pubDate|updated|dc:date)>/gi;
    const dates = [];
    let dm;
    while ((dm = dateRe.exec(txt)) !== null) {
      const d = new Date(dm[1].trim());
      if (!isNaN(d.getTime())) dates.push(d);
    }
    dates.sort((a, b) => b - a);
    const latestDate = dates.length ? dates[0].toISOString().slice(0, 10) : null;

    return { ok: true, live: true, httpCode: code, itemCount, latestDate };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * BUILD MOM-relevant Google News keyword feeds for every active feed domain.
 * Generates one combined feed URL per domain: site:DOMAIN + (kw1 OR kw2 ...) with freshness filter.
 * payload: { keywords: "Singapore workforce, labour market", freshness: "w" }
 * Returns: { ok, feeds: [{domain, source, url}], keywords, freshness, totalDomains }
 */
function ui_buildMomKeywordFeeds(payload) {
  try {
    payload = payload || {};
    const keywords = rss_parseKeywordList_(payload.keywords);
    const validFreshness = ["d", "w", "m", "y"];
    const freshness = validFreshness.includes(String(payload.freshness || "w")) ? String(payload.freshness) : "w";

    if (!keywords.length) return { ok: false, message: "No keywords provided." };

    const activeFeeds = repo_getActiveFeeds_();
    const domainMeta = new Map();
    activeFeeds.forEach(feed => {
      const sourceName = String(feed.sourceName || "").trim();
      const domain = rss_extractDomainFromUrl_(feed.url);
      if (!domain) return;
      if (!domainMeta.has(domain)) domainMeta.set(domain, { domain, sources: new Set() });
      if (sourceName) domainMeta.get(domain).sources.add(sourceName);
    });

    const feeds = [];
    domainMeta.forEach(({ domain, sources }) => {
      const sourceName = Array.from(sources).sort().join(" / ") || domain;
      // Build: site:DOMAIN ("kw1" OR "kw2" OR ...)
      const kwQuery = keywords.map(k => `"${k}"`).join(" OR ");
      const query = `site:${domain} (${kwQuery})`;
      const feedUrl =
        "https://news.google.com/rss/search" +
        "?q=" + encodeURIComponent(query) +
        "&tbs=qdr:" + freshness +
        "&hl=en-SG&gl=SG&ceid=SG:en";
      feeds.push({ domain, source: sourceName, url: feedUrl });
    });

    // Sort alphabetically by domain
    feeds.sort((a, b) => a.domain.localeCompare(b.domain));

    return { ok: true, feeds, keywords, freshness, totalDomains: feeds.length };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * ADD multiple RSS feeds in bulk (skips duplicates).
 * payload: { feeds: [{url, source, tags, notes, active}] }
 * Returns: { ok, added, skipped }
 */
function ui_addBulkFeeds(payload) {
  try {
    payload = payload || {};
    const feeds = Array.isArray(payload.feeds) ? payload.feeds : [];
    if (!feeds.length) return { ok: true, added: 0, skipped: 0 };

    const ss = getSpreadsheet_();
    const sheetName = rss_getRssFeedsSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const appendResult = rss_appendFeedObjects_(sh, feeds.map(f => ({
      url: rss_trimFeedText_(f && f.url),
      source: rss_trimFeedText_(f && (f.source || f.sourceName)),
      tags: rss_trimFeedText_(f && f.tags),
      notes: rss_trimFeedText_((f && f.notes) || "auto-generated"),
      active: !(f && f.active === false)
    })));

    return { ok: true, added: appendResult.added, skipped: appendResult.skipped, rows: appendResult.rows };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/* =========================================================================
 * Article Repository UI APIs
 * ========================================================================= */

/**
 * Bootstrap load for Article Repository tab.
 * Returns all repository articles with facets for client-side filtering.
 */
function ui_getRepoArticles_v1() {
  try {
    const ss = getSpreadsheet_();
    const sheetName = repo_getRepoSheetName_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) {
      return {
        ok: true, sheet: sheetName,
        meta: { total: 0 },
        facets: { themes: [], sources: [], sections: [], weeks: [] },
        rows: []
      };
    }

    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    const range = sh.getRange(1, 1, lastRow, lastCol);
    const display = range.getDisplayValues().map(r => r.map(c => String(c || "").trim()));

    const headers = display[0];
    const norm = (s) =>
      String(s || "").trim().toLowerCase().replace(/\s+/g, " ").replace(/[_\-]+/g, " ").replace(/[^\w\s]/g, "");

    const headerMap = {};
    headers.forEach((h, i) => { const k = norm(h); if (k) headerMap[k] = i; });

    const findCol = (aliases) => {
      for (const a of aliases) {
        const k = norm(a);
        if (k in headerMap) return headerMap[k];
      }
      return -1;
    };

    const idx = {
      title:      findCol(["title"]),
      link:       findCol(["link", "url"]),
      pubDate:    findCol(["published date", "date"]),
      source:     findCol(["source"]),
      theme:      findCol(["theme"]),
      poi:        findCol(["point of interest", "poi"]),
      section:    findCol(["section title", "section"]),
      summary:    findCol(["llm summary", "summary"]),
      relevance:  findCol(["relevance"]),
      llmScore:   findCol(["llm score"]),
      reportWeek: findCol(["report week"]),
      dateSent:   findCol(["date sent"]),
      tags:       findCol(["tags"]),
      notes:      findCol(["notes"]),
      pdfFileId:  findCol(["pdf file id", "pdf"]),
    };

    const inc = (obj, key) => { if (!key) return; obj[key] = (obj[key] || 0) + 1; };
    const themeCounts = {}, sourceCounts = {}, sectionCounts = {}, weekCounts = {};

    const data = display.slice(1);
    const rows = [];

    data.forEach((r, i) => {
      const title = (idx.title >= 0) ? r[idx.title] : "";
      const link  = (idx.link >= 0) ? r[idx.link] : "";
      if (!title && !link) return;

      const theme = (idx.theme >= 0) ? r[idx.theme] : "";
      const source = (idx.source >= 0) ? r[idx.source] : "";
      const section = (idx.section >= 0) ? r[idx.section] : "";
      const week = (idx.reportWeek >= 0) ? r[idx.reportWeek] : "";

      inc(themeCounts, theme);
      inc(sourceCounts, source);
      inc(sectionCounts, section);
      inc(weekCounts, week);

      const pdfId = (idx.pdfFileId >= 0) ? r[idx.pdfFileId] : "";

      rows.push({
        rowNo: i + 2,
        title: title,
        link: link,
        pubDate: (idx.pubDate >= 0) ? r[idx.pubDate] : "",
        source: source,
        theme: theme,
        poi: (idx.poi >= 0) ? r[idx.poi] : "",
        section: section,
        summary: (idx.summary >= 0) ? r[idx.summary] : "",
        relevance: (idx.relevance >= 0) ? r[idx.relevance] : "",
        llmScore: (idx.llmScore >= 0) ? r[idx.llmScore] : "",
        reportWeek: week,
        dateSent: (idx.dateSent >= 0) ? r[idx.dateSent] : "",
        tags: (idx.tags >= 0) ? r[idx.tags] : "",
        notes: (idx.notes >= 0) ? r[idx.notes] : "",
        pdfFileId: pdfId,
        pdfUrl: pdfId ? ("https://drive.google.com/file/d/" + pdfId + "/view") : ""
      });
    });

    const toFacet = (counts) =>
      Object.entries(counts)
        .filter(([k]) => k)
        .map(([value, count]) => ({ value, count }))
        .sort((a, b) => b.count - a.count);

    return {
      ok: true,
      sheet: sheetName,
      meta: { total: rows.length },
      facets: {
        themes: toFacet(themeCounts),
        sources: toFacet(sourceCounts),
        sections: toFacet(sectionCounts),
        weeks: toFacet(weekCounts)
      },
      rows: rows
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Editable field whitelist: payload key → lowercase header name.
 */
var REPO_EDITABLE_FIELDS_ = {
  title: "title",
  source: "source",
  theme: "theme",
  poi: "point of interest",
  section: "section title",
  summary: "llm summary",
  tags: "tags",
  notes: "notes"
};

/**
 * Update editable fields for a repository article.
 * payload: { rowIndex: number, title?: string, source?: string, theme?: string,
 *            poi?: string, section?: string, summary?: string, tags?: string, notes?: string }
 */
function ui_updateRepoArticle_v1(payload) {
  try {
    const rowIndex = Number(payload?.rowIndex);
    if (!rowIndex || rowIndex < 2) return { ok: false, message: "Invalid row index" };

    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(repo_getRepoSheetName_());
    if (!sh) return { ok: false, message: "Repository sheet not found" };

    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const hmap = headerMap_(headers);

    var updated = 0;
    for (var key in REPO_EDITABLE_FIELDS_) {
      if (payload[key] === undefined) continue;
      var col = hmap[REPO_EDITABLE_FIELDS_[key]];
      if (!col) continue;
      sh.getRange(rowIndex, col).setValue(String(payload[key] || ""));
      updated++;
    }

    if (!updated) return { ok: false, message: "No valid fields to update" };
    return { ok: true, updated: updated };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Delete repository articles by row indices.
 */
function ui_deleteRepoArticles_v1(payload) {
  try {
    const indices = (payload?.rowIndices || []).map(Number).filter(n => n >= 2).sort((a, b) => b - a);
    if (!indices.length) return { ok: false, message: "No valid row indices" };

    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(repo_getRepoSheetName_());
    if (!sh) return { ok: false, message: "Repository sheet not found" };

    // Delete from bottom up to preserve indices
    indices.forEach(row => {
      if (row <= sh.getLastRow()) sh.deleteRow(row);
    });

    return { ok: true, removed: indices.length };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Manually add an article to the repository by URL.
 */
function ui_manualArchiveArticle_v1(payload) {
  try {
    const url = String(payload?.url || "").trim();
    if (!url) return { ok: false, message: "Missing URL" };

    // Check for duplicates
    const existingLinks = repo_getRepoArticleLinks_();
    if (existingLinks.has(normalizeLink_(url))) {
      return { ok: false, message: "Article already in repository" };
    }

    // Fetch article meta
    const resolvedUrl = (typeof resolveUrlIfGoogleNews_ === "function")
      ? (resolveUrlIfGoogleNews_(url) || url)
      : url;
    const meta = (typeof fetchArticleMeta_ === "function")
      ? fetchArticleMeta_(resolvedUrl)
      : { title: "", text: "" };

    // Enrich from Raw Articles if possible
    const extra = repo_enrichTopicFromRawSheet_(resolvedUrl);

    // Generate PDF if archive saving is available
    var pdfFileId = "";
    try {
      var folderId = "";
      try {
        folderId = PropertiesService.getScriptProperties().getProperty("REPO_FOLDER_ID") || "";
      } catch (e) {}
      if (!folderId && typeof DEFAULT_REPO_FOLDER_ID !== "undefined") {
        folderId = String(DEFAULT_REPO_FOLDER_ID || "").trim();
      }
      folderId = normalizeDriveId_(folderId);

      if (folderId && typeof pdf_makeArticlePdf_ === "function") {
        var pdfRes = pdf_makeArticlePdf_(resolvedUrl, pdf_defaultEmailOpts_());
        if (pdfRes && pdfRes.pdfBlob) {
          var bucketLabel = repo_pickArchiveBucketLabel_(
            extra,
            { poi: extra.poi || "", sectionTitle: "", theme: extra.theme || String(payload.theme || "").trim() },
            String(payload.theme || "").trim()
          );
          var publicationName = String(meta.siteName || "").trim();
          var preferredFilename = repo_buildArchivePdfName_(meta.title || "Article", publicationName, "");
          var saved = repo_savePdfToArchive_(
            pdfRes.pdfBlob,
            meta.title || "Article",
            bucketLabel,
            extra.publishedDate,
            preferredFilename,
            publicationName
          );
          pdfFileId = saved.fileId || "";
        }
      }
    } catch (pdfErr) {
      Logger.log("Manual archive PDF error: " + pdfErr);
    }

    var now = new Date();
    var weekLabel = (typeof rpt_getWeekOfMondayLabel_ === "function")
      ? rpt_getWeekOfMondayLabel_(now)
      : "";

    var row = [
      String(meta.title || "").trim() || "Untitled",       // A: Title
      resolvedUrl,                                          // B: Link
      extra.publishedDate || "",                            // C: Published Date
      String(meta.siteName || "").trim(),                   // D: Source
      extra.theme || String(payload.theme || "").trim(),    // E: Theme
      extra.poi || "",                                      // F: POI
      "",                                                   // G: Section Title
      "",                                                   // H: LLM Summary
      "",                                                   // I: Relevance
      extra.llmScore || 0,                                  // J: LLM Score
      weekLabel,                                            // K: Report Week
      now,                                                  // L: Date Sent
      String(payload.tags || "").trim(),                    // M: Tags
      String(payload.notes || "").trim(),                   // N: Notes
      pdfFileId                                             // O: PDF File ID
    ];

    repo_appendRepoArticles_([row]);
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Regenerate PDF for a repository article.
 * payload: { rowIndex: number }
 */
function ui_regenRepoPdf_v1(payload) {
  try {
    var rowIndex = Number(payload?.rowIndex);
    if (!rowIndex || rowIndex < 2) return { ok: false, message: "Invalid row index" };

    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(repo_getRepoSheetName_());
    if (!sh) return { ok: false, message: "Repository sheet not found" };

    var lastCol = sh.getLastColumn();
    var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var hmap = headerMap_(headers);
    var rowData = sh.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    var link = String(rowData[(hmap["link"] || 2) - 1] || "").trim();
    if (!link) return { ok: false, message: "No article link found" };

    var title = String(rowData[(hmap["title"] || 1) - 1] || "Article").trim();
    var theme = String(rowData[(hmap["theme"] || 5) - 1] || "").trim();
    var poi = String(rowData[(hmap["point of interest"] || hmap["poi"] || 6) - 1] || "").trim();
    var source = String(rowData[(hmap["source"] || 4) - 1] || "").trim();
    var pubDate = rowData[(hmap["published date"] || 3) - 1] || "";

    // Resolve Google News wrappers
    var resolvedUrl = (typeof resolveUrlIfGoogleNews_ === "function")
      ? (resolveUrlIfGoogleNews_(link) || link)
      : link;

    // Generate PDF
    var pdfRes = pdf_makeArticlePdf_(resolvedUrl, pdf_defaultEmailOpts_());
    if (!pdfRes || !pdfRes.pdfBlob) {
      return { ok: false, message: "PDF generation failed — no blob returned" };
    }

    // Save to Drive archive
    var bucketLabel = repo_pickArchiveBucketLabel_({ theme: theme, poi: poi }, { sectionTitle: "", theme: theme, poi: poi }, theme);
    var preferredFilename = repo_buildArchivePdfName_(title, source || pdfRes.siteName || "", "");
    var saved = repo_savePdfToArchive_(
      pdfRes.pdfBlob,
      title,
      bucketLabel,
      pubDate,
      preferredFilename,
      source || pdfRes.siteName || ""
    );
    var pdfFileId = saved.fileId || "";
    if (!pdfFileId) return { ok: false, message: "PDF save failed — no file ID returned" };

    // Write PDF File ID back to sheet
    var colPdf = hmap["pdf file id"] || 15;
    sh.getRange(rowIndex, colPdf).setValue(pdfFileId);

    return {
      ok: true,
      pdfFileId: pdfFileId,
      pdfUrl: "https://drive.google.com/file/d/" + pdfFileId + "/view"
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

/**
 * Refresh article metadata from the source URL.
 * Returns fresh data for the frontend to preview before saving.
 * payload: { rowIndex: number }
 */
function ui_refreshRepoArticleMeta_v1(payload) {
  try {
    var rowIndex = Number(payload?.rowIndex);
    if (!rowIndex || rowIndex < 2) return { ok: false, message: "Invalid row index" };

    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(repo_getRepoSheetName_());
    if (!sh) return { ok: false, message: "Repository sheet not found" };

    var lastCol = sh.getLastColumn();
    var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var hmap = headerMap_(headers);
    var rowData = sh.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    var link = String(rowData[(hmap["link"] || 2) - 1] || "").trim();
    if (!link) return { ok: false, message: "No article link found" };

    // Resolve Google News wrappers
    var resolvedUrl = (typeof resolveUrlIfGoogleNews_ === "function")
      ? (resolveUrlIfGoogleNews_(link) || link)
      : link;

    // Fetch fresh metadata
    var meta = (typeof fetchArticleMeta_ === "function")
      ? fetchArticleMeta_(resolvedUrl)
      : {};

    // Enrich from Raw Articles sheet
    var extra = repo_enrichTopicFromRawSheet_(resolvedUrl);

    return {
      ok: true,
      meta: {
        title: String(meta.title || "").trim(),
        source: String(meta.siteName || meta.source || "").trim(),
        theme: extra.theme || "",
        poi: extra.poi || "",
        llmScore: extra.llmScore || 0
      }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}
