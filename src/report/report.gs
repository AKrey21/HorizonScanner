/******************************
 * Report.gs — Futurescan UI Entry Points
 *
 * Keeps UI functions small.
 * Heavy lifting lives in:
 * - ReportLib.gs (link parsing, resolver, AI, preview rendering, helpers)
 * - Email.gs     (v1/v2 email HTML + EML multipart builder)
 *
 * Optional dependency:
 * - BannerConfig.gs: const FS_BANNER_FILE_ID = "YOUR_DRIVE_FILE_ID";
 ******************************/

// Optional: cap the number of links processed (kept at 5)
const MAX_REPORT_LINKS = 5;

// Cache key for topics built during preview (reused by email builder)
const RPT_TOPICS_CACHE_KEY_ = "RPT_TOPICS_CACHE_V1";
const RPT_TOPICS_CACHE_TTL_ = 600; // 10 minutes

/* =========================================================================
 * UI: Generate preview HTML (your existing report blocks)
 * ========================================================================= */

function ui_generateFuturescanReportFromLinks(linksText) {
  rpt_clearProgress_();

  try {
    const includePdf = (typeof ENABLE_PDF_GENERATION !== "undefined")
      ? !!ENABLE_PDF_GENERATION
      : false;

    const topics = rpt_buildTopicsFromLinks_(linksText, {
      includePdf
    });

    // Cache topics so the email builder can reuse them (avoids re-fetching)
    rpt_cacheTopics_(linksText, topics);

    const weekLabel = rpt_getWeekOfMondayLabel_(new Date());

    return buildFuturescansPreviewHtml_(topics, weekLabel);
  } catch (e) {
    rpt_setProgress_("error", (e && e.message) ? e.message : String(e));
    throw e;
  }
}

function ui_getReportProgress_v1() {
  try {
    var raw = CacheService.getScriptCache().get(RPT_PROGRESS_CACHE_KEY_);
    if (!raw) return { ok: true, phase: "", detail: "", ts: 0 };
    var obj = JSON.parse(raw);
    return { ok: true, phase: obj.phase || "", detail: obj.detail || "", ts: obj.ts || 0 };
  } catch (e) {
    return { ok: true, phase: "", detail: "", ts: 0 };
  }
}

function ui_getArticleFullText(url) {
  const inputUrl = String(url || "").trim();
  if (!inputUrl) throw new Error("Missing article URL.");

  const resolvedUrl = resolveUrlIfGoogleNews_(inputUrl) || inputUrl;
  const article = rpt_fetchArticleMetaSafe_(resolvedUrl, inputUrl);

  return {
    inputUrl,
    resolvedUrl,
    finalUrl: article.url || resolvedUrl,
    title: article.title || "Untitled",
    description: article.description || "",
    text: article.text || "",
    textLength: String(article.text || "").length
  };
}

function ui_getFuturescansPreviewSample() {
  const weekLabel = "DD MMM 2025";
  const topics = [
    {
      topicNo: 1,
      sectionTitle: "<Topic>",
      title: "[Title]",
      relevance20: "&lt;How are these topics or issues relevant to Singapore or MOM, 20 words&gt;",
      summaryHtml: "[AI-generated summary with 1-2 key points bolded, 80 words]",
      imageUrl: "",
      articleUrl: "#",
      attachmentLabel: "Article 1 \u2013 xxx.pdf"
    },
    {
      topicNo: 2,
      sectionTitle: "<Topic>",
      title: "[Title]",
      relevance20: "&lt;How are these topics or issues relevant to Singapore or MOM, 20 words&gt;",
      summaryHtml: "[AI-generated summary with 1-2 key points bolded, 80 words]",
      imageUrl: "",
      articleUrl: "#",
      attachmentLabel: "Article 2 \u2013 xxx.pdf"
    },
    {
      topicNo: 3,
      sectionTitle: "<Topic>",
      title: "[Title]",
      relevance20: "&lt;How are these topics or issues relevant to Singapore or MOM, 20 words&gt;",
      summaryHtml: "[AI-generated summary with 1-2 key points bolded, 80 words]",
      imageUrl: "",
      articleUrl: "#",
      attachmentLabel: "Article 3 \u2013 xxx.pdf"
    },
    {
      topicNo: 4,
      sectionTitle: "<Topic>",
      title: "[Title]",
      relevance20: "&lt;How are these topics or issues relevant to Singapore or MOM, 20 words&gt;",
      summaryHtml: "[AI-generated summary with 1-2 key points bolded, 80 words]",
      imageUrl: "",
      articleUrl: "#",
      attachmentLabel: "Article 4 \u2013 xxx.pdf"
    }
  ];

  return buildFuturescansPreviewHtml_(topics, weekLabel);
}

/* =========================================================================
 * UI: Approved picks sidebar (LLM cache -> Weekly Picks fallback)
 * ========================================================================= */

function ui_getApprovedPicks() {
  return rpt_getApprovedPicks_();
}

function rpt_getApprovedPicks_() {
  const llmPicks = rpt_getApprovedPicksFromLlm_();
  if (llmPicks.length) return llmPicks;
  return rpt_getWeeklyPicks_();
}

function rpt_getApprovedPicksFromLlm_() {
  if (typeof raw_readLlmRankSheet_ !== "function") return [];
  const cache = raw_readLlmRankSheet_();
  const results = Array.isArray(cache?.results) ? cache.results : [];
  if (!results.length) return [];

  const items = results
    .filter(item => isLlmRecommended_(item?.llm || {}))
    .map(item => ({
      title: String(item?.title || item?.llm?.title || "").trim(),
      url: String(item?.url || item?.llm?.url || "").trim()
    }))
    .filter(item => item.url);

  return items;
}

function rpt_getWeeklyPicks_() {
  const ss = getSpreadsheet_();
  const sheetName = (typeof PICKS_SHEET !== "undefined" && PICKS_SHEET) ? PICKS_SHEET : "Weekly Picks";
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return [];

  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const hmap = (typeof headerMap_ === "function")
    ? headerMap_(headers)
    : headerMap_(headers);

  const colTitle = hmap["title"] || 1;
  const colLink = hmap["link"] || hmap["url"] || 2;
  const colDate = hmap["date"] || 0;
  const colScore = hmap["score"] || 0;

  const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const rows = values.map(row => ({
    title: String(row[colTitle - 1] || "").trim(),
    url: String(row[colLink - 1] || "").trim(),
    date: colDate ? row[colDate - 1] : "",
    score: colScore ? Number(row[colScore - 1]) || 0 : null
  })).filter(item => item.title && item.url);

  if (!rows.length) return [];

  const hasScore = colScore > 0;
  rows.sort((a, b) => {
    if (hasScore && b.score !== a.score) return b.score - a.score;
    return safeDateMs_(b.date) - safeDateMs_(a.date);
  });

  return rows.slice(0, 12).map(item => ({ title: item.title, url: item.url }));
}

/* =========================================================================
 * UI: Generate Outlook draft (.eml) v1 — simple HTML (external images)
 * Returns: { filename, b64 }
 * ========================================================================= */

function ui_buildOutlookEmlFromLinks_v1(linksText) {
  // Reuse topics from preview cache to avoid re-fetching articles & re-resolving Google News URLs
  const topics = rpt_getCachedTopics_(linksText) ||
    rpt_buildTopicsFromLinks_(linksText, { includePdf: false });

  const weekLabel = rpt_getWeekOfMondayLabel_(new Date());
  const subject = `FutureScans@MOM: Week of ${weekLabel}`;

  const htmlBody = buildFuturescansEmailHtml_v1_(topics, weekLabel);

  // Minimal RFC822 EML content
  const eml =
    `Subject: ${subject}\r\n` +
    `X-Unsent: 1\r\n` +
    `MIME-Version: 1.0\r\n` +
    `Content-Type: text/html; charset="UTF-8"\r\n` +
    `Content-Transfer-Encoding: 8bit\r\n` +
    `\r\n` +
    htmlBody;

  const b64 = Utilities.base64EncodeWebSafe(eml);
  const filename = `FutureScans_${weekLabel.replace(/ /g, "_")}.eml`;
  return { filename, b64 };
}

/* =========================================================================
 * UI: Generate Outlook draft (.eml) v2 — EmailTemplateBody.html + CID images + PDFs
 * Returns: { filename, b64 }
 * ========================================================================= */

function ui_buildOutlookEmlFromLinks_v2(linksText, opts) {
  opts = opts || {};
  // Reuse topics from preview cache to avoid re-fetching articles & re-resolving Google News URLs
  const topics = rpt_getCachedTopics_(linksText) ||
    rpt_buildTopicsFromLinks_(linksText, { includePdf: false });

  const weekLabel = rpt_getWeekOfMondayLabel_(new Date());
  const subject = `FutureScans@MOM: Week of ${weekLabel}`;

  const pkg = buildFuturescansEmailPackage_v3_(subject, topics, weekLabel, {
    makePdf: true,
    pdfMode: "replica"
  });
  const eml = buildEmlMultipartMixed_v3_(
    pkg.subject,
    pkg.htmlBody,
    pkg.inlineImages,
    pkg.attachments
  );

  var archiveToRepo = opts.archiveToRepo !== false;
  var archivedCount = 0;
  var archivedPdfCount = 0;

  // Archive sent articles to repository (sheet + Drive PDFs)
  if (archiveToRepo) {
    try {
      var archiveRes = repo_archiveTopicsToRepo_(topics, weekLabel, pkg.attachments || []) || {};
      archivedCount = Number(archiveRes.archived || 0);
      archivedPdfCount = Number(archiveRes.pdfSaved || 0);
    } catch (e) {
      Logger.log("repo_archiveTopicsToRepo_ error: " + e);
    }
  }

  const b64 = Utilities.base64EncodeWebSafe(eml);
  const filename = `FutureScans_${weekLabel.replace(/ /g, "_")}.eml`;
  return {
    filename,
    b64,
    archivedToRepo: archiveToRepo,
    archivedCount: archivedCount,
    archivedPdfCount: archivedPdfCount
  };
}

/* =========================================================================
 * Optional: Banner debug helper (v2)
 * ========================================================================= */

function ui_debugBanner_v2() {
  const id = getFsBannerFileId_();
  if (!id) {
    return {
      ok: false,
      reason: "FS_BANNER_FILE_ID missing/empty (BannerConfig.gs not loaded or const not set)"
    };
  }

  try {
    const f = DriveApp.getFileById(id);
    const b = f.getBlob();
    return {
      ok: true,
      fileName: f.getName(),
      mime: b.getContentType(),
      sizeBytes: b.getBytes().length,
      outlookInlineAllowed: isOutlookInlineImageMime_(b.getContentType())
    };
  } catch (e) {
    return { ok: false, reason: String(e && e.message ? e.message : e) };
  }
}

function rpt_getWeekOfMondayLabel_(dateValue) {
  const tz = Session.getScriptTimeZone();
  const monday = rpt_startOfWeekMonday_(dateValue, tz);
  return Utilities.formatDate(monday, tz, "dd MMM yyyy");
}

/* =========================================================================
 * Topic caching: preview → email reuse
 * Avoids re-fetching articles, re-resolving Google News URLs, and
 * re-generating AI summaries when the user downloads the email right
 * after previewing.
 * ========================================================================= */

function rpt_topicsCacheFingerprint_(linksText) {
  const lines = (linksText || "")
    .split("\n")
    .map(function(s) { return String(s || "").trim(); })
    .filter(Boolean)
    .sort();
  return lines.join("|");
}

function rpt_cacheTopics_(linksText, topics) {
  try {
    var fingerprint = rpt_topicsCacheFingerprint_(linksText);
    var safeTopics = (topics || []).map(function(topic) {
      var clone = Object.assign({}, topic);
      if (clone.articleUrl) clone.articleUrl = sanitizeHttpUrl_(clone.articleUrl);
      if (clone.imageUrl) clone.imageUrl = sanitizeHttpUrl_(clone.imageUrl);
      if (clone.pdfUrl) clone.pdfUrl = sanitizeHttpUrl_(clone.pdfUrl);
      return clone;
    });
    var payload = JSON.stringify({ fp: fingerprint, topics: safeTopics });
    CacheService.getScriptCache().put(RPT_TOPICS_CACHE_KEY_, payload, RPT_TOPICS_CACHE_TTL_);
  } catch (e) {
    Logger.log("[RPT CACHE] Failed to cache topics: " + e);
  }
}

function rpt_sanitizeCachedTopics_(topics) {
  if (!Array.isArray(topics) || !topics.length) return null;

  var out = [];
  for (var i = 0; i < topics.length; i++) {
    var topic = Object.assign({}, topics[i] || {});
    var rawArticleUrl = String(topic.articleUrl || "").trim();
    if (rawArticleUrl) {
      if (isCorruptedUrlString_(rawArticleUrl)) return null;
      topic.articleUrl = sanitizeHttpUrl_(rawArticleUrl);
      if (!/^https?:\/\//i.test(topic.articleUrl)) return null;
    }

    if (topic.imageUrl) topic.imageUrl = sanitizeHttpUrl_(topic.imageUrl);
    if (topic.pdfUrl) topic.pdfUrl = sanitizeHttpUrl_(topic.pdfUrl);
    out.push(topic);
  }

  return out;
}

function rpt_getCachedTopics_(linksText) {
  try {
    var raw = CacheService.getScriptCache().get(RPT_TOPICS_CACHE_KEY_);
    if (!raw) return null;
    var cached = JSON.parse(raw);
    var fingerprint = rpt_topicsCacheFingerprint_(linksText);
    if (cached.fp === fingerprint && Array.isArray(cached.topics) && cached.topics.length) {
      var safeTopics = rpt_sanitizeCachedTopics_(cached.topics);
      if (safeTopics && safeTopics.length) {
        Logger.log("[RPT CACHE] Reusing " + safeTopics.length + " cached topics from preview.");
        return safeTopics;
      }
      Logger.log("[RPT CACHE] Discarded cached topics due to corrupted URL data. Rebuilding from source links.");
    }
  } catch (e) {
    Logger.log("[RPT CACHE] Failed to read topic cache: " + e);
  }
  return null;
}

/* =========================================================================
 * UI: Diagnose fetch for a URL (test what content sources return)
 * ========================================================================= */

function ui_diagnoseFetchUrl_v1(url) {
  var inputUrl = String(url || "").trim();
  if (!inputUrl) return { ok: false, message: "Missing URL." };

  var result = { ok: true, inputUrl: inputUrl };

  // 1. Direct fetch diagnosis
  try {
    var resp = UrlFetchApp.fetch(inputUrl, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": BROWSER_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9"
      }
    });
    var directHtml = resp.getContentText();
    var directText = extractReadableText_(directHtml);
    result.direct = {
      httpCode: resp.getResponseCode(),
      htmlLength: directHtml.length,
      blocked: isBlockedArticleText_(directHtml),
      truncated: isLikelyTruncatedArticleText_(directText || directHtml),
      textSnippet: directText.slice(0, 300)
    };
  } catch (e) {
    result.direct = { httpCode: 0, error: e.message || String(e) };
  }

  // 2. Google Cache check
  try {
    var cacheUrl = "https://webcache.googleusercontent.com/search?q=cache:" + encodeURIComponent(inputUrl);
    var cacheResp = UrlFetchApp.fetch(cacheUrl, {
      followRedirects: true, muteHttpExceptions: true,
      headers: { "User-Agent": BROWSER_USER_AGENT }
    });
    result.googleCache = {
      httpCode: cacheResp.getResponseCode(),
      htmlLength: cacheResp.getContentText().length,
      available: cacheResp.getResponseCode() < 400 && cacheResp.getContentText().length > 500
    };
  } catch (e) {
    result.googleCache = { available: false, error: e.message || String(e) };
  }

  // 3. Wayback Machine check
  try {
    var wbCheckUrl = "https://archive.org/wayback/available?url=" + encodeURIComponent(inputUrl);
    var wbResp = UrlFetchApp.fetch(wbCheckUrl, { muteHttpExceptions: true });
    var wbData = JSON.parse(wbResp.getContentText());
    var snapshot = wbData && wbData.archived_snapshots && wbData.archived_snapshots.closest;
    result.wayback = {
      available: !!(snapshot && snapshot.available),
      snapshotUrl: snapshot ? snapshot.url : null,
      timestamp: snapshot ? snapshot.timestamp : null
    };
  } catch (e) {
    result.wayback = { available: false, error: e.message || String(e) };
  }

  // 4. Full pipeline test (uses fallback chain)
  try {
    var meta = fetchArticleMeta_(inputUrl);
    result.pipeline = {
      title: meta.title,
      hasText: !!(meta.text && meta.text.length > 80),
      textLength: (meta.text || "").length,
      hasImage: !!(meta.ogImage),
      siteName: meta.siteName || "",
      fetchSource: meta.fetchSource || "",
      truncated: isLikelyTruncatedArticleText_(meta.text || "")
    };
  } catch (e) {
    result.pipeline = { error: e.message || String(e) };
  }

  return result;
}

function rpt_startOfWeekMonday_(dateValue, tz) {
  const source = dateValue instanceof Date ? dateValue : new Date(dateValue || Date.now());
  const safeDate = new Date(source.getTime());
  const isoDay = Number(Utilities.formatDate(safeDate, tz, "u")) || 1; // Mon=1 ... Sun=7
  const offset = (isoDay + 6) % 7;
  safeDate.setDate(safeDate.getDate() - offset);
  return safeDate;
}
