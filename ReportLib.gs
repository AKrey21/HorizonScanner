/******************************
 * ReportLib.gs — Futurescan core helpers
 *
 * Responsibilities:
 * - Parse links
 * - Resolve Google News wrapper → publisher URL
 * - Fetch article meta (via your existing fetchArticleMeta_)
 * - AI summarisation (via your existing aiGenerateJson_)
 * - Optional PDF hook (pdf_makeArticlePdf_) kept but gated by caller
 * - Preview block rendering helpers
 ******************************/

/* =========================================================================
 * Report progress tracking (CacheService-based, same pattern as ingest)
 * Frontend polls ui_getReportProgress_v1() to read live updates.
 * ========================================================================= */

var RPT_PROGRESS_CACHE_KEY_ = "RPT_PROGRESS_V1";

function rpt_setProgress_(phase, detail) {
  try {
    var payload = JSON.stringify({
      phase: phase || "",
      detail: detail || "",
      ts: Date.now()
    });
    CacheService.getScriptCache().put(RPT_PROGRESS_CACHE_KEY_, payload, 300);
  } catch (e) { /* non-fatal */ }
}

function rpt_clearProgress_() {
  try {
    CacheService.getScriptCache().remove(RPT_PROGRESS_CACHE_KEY_);
  } catch (e) { /* ignore */ }
}

/* =========================================================================
 * Raw Articles sheet lookup — reuse cached LLM data for fallback
 * ========================================================================= */

function rpt_lookupRawArticleData_(url) {
  if (!url) return null;
  try {
    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(RAW_SHEET);
    if (!sh || sh.getLastRow() < 2) return null;

    var lastCol = Math.max(7, sh.getLastColumn());
    var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var hmap = headerMap_(headers);
    var data = sh.getRange(2, 1, sh.getLastRow() - 1, lastCol).getValues();

    var normUrl = normalizeLink_(url);
    var colLink    = (hmap["link"] || hmap["url"] || 2) - 1;
    var colTitle   = (hmap["title"] || 1) - 1;
    var colDate    = (hmap["date"] || 3) - 1;
    var colSource  = (hmap["source"] || 4) - 1;
    var colTheme   = (hmap["theme"] || 5) - 1;
    var colPoi     = (hmap["point of interest"] || hmap["poi"] || 6) - 1;
    var colKw      = (hmap["matching keywords"] || hmap["keywords"] || 7) - 1;
    var colSummary = (hmap["llm summary"] || 0) - 1;
    var colScore   = (hmap["llm score"] || 0) - 1;
    var colRec     = (hmap["llm recommendation"] || 0) - 1;
    var colReasons = (hmap["llm reasons"] || 0) - 1;

    for (var i = 0; i < data.length; i++) {
      if (normalizeLink_(data[i][colLink]) === normUrl) {
        var llmSummary = colSummary >= 0 ? String(data[i][colSummary] || "").trim() : "";
        var llmReasons = colReasons >= 0 ? String(data[i][colReasons] || "").trim() : "";
        var llmScore   = colScore >= 0 ? (Number(data[i][colScore]) || 0) : 0;
        var title      = String(data[i][colTitle] || "").trim();
        var theme      = String(data[i][colTheme] || "").trim();

        // Return data if ANY useful LLM field exists (not just summary)
        if (!llmSummary && !llmReasons && llmScore <= 0 && !title) return null;

        return {
          title:       title,
          theme:       theme,
          poi:         String(data[i][colPoi] || "").trim(),
          date:        data[i][colDate] || "",
          source:      String(data[i][colSource] || "").trim(),
          keywords:    String(data[i][colKw] || "").trim(),
          llmSummary:  llmSummary,
          llmScore:    llmScore,
          llmRecommendation: colRec >= 0 ? String(data[i][colRec] || "").trim() : "",
          llmReasons:  llmReasons
        };
      }
    }
    return null;
  } catch (e) {
    Logger.log("rpt_lookupRawArticleData_ error: " + e);
    return null;
  }
}

/* =========================================================================
 * Public helper: build topics from user links
 * Returns array of topic objects:
 * { topicNo, title, relevance20, summaryHtml, imageUrl, pdfUrl, articleUrl, sectionTitle }
 * ========================================================================= */

function rpt_buildTopicsFromLinks_(linksText, opts) {
  const options = opts || {};
  const includePdf = !!options.includePdf;

  const links = rpt_parseLinks_(linksText);
  if (links.length < 3) throw new Error("Please provide at least 3 links.");

  const total = links.length;
  const topics = [];

  // ── Overall time budget ──
  // GAS hard limit is 360s (6 min). Reserve 45s buffer for template rendering,
  // caching, and return serialisation.
  const RPT_MAX_RUNTIME_MS = 300000; // 5 minutes
  const pipelineT0 = Date.now();
  var remainingMs = function() { return Math.max(0, RPT_MAX_RUNTIME_MS - (Date.now() - pipelineT0)); };

  rpt_setProgress_("init", "Starting report generation for " + total + " articles…");

  // ═══════════════════════════════════════════════════════════════════════
  // PHASE 1: Resolve URLs + cache lookup (sequential, fast — no heavy I/O)
  // ═══════════════════════════════════════════════════════════════════════
  var articleCtx = []; // per-article context built up through phases

  for (var ri = 0; ri < links.length; ri++) {
    var inputUrl = links[ri];
    rpt_setProgress_("resolve", "Resolving URL " + (ri + 1) + "/" + total + "…");

    var cached = rpt_lookupRawArticleData_(inputUrl);
    var hasCachedFallback = cached && (
      (cached.llmSummary && cached.llmSummary.length > 30) ||
      (cached.llmReasons && cached.llmReasons.length > 30) ||
      (cached.title && cached.theme)
    );

    // Resolve Google News wrapper → publisher URL
    var resolveBudgetMs = hasCachedFallback ? 8000 : 20000;
    var resolved = resolveUrlIfGoogleNews_(inputUrl, { timeBudgetMs: resolveBudgetMs });
    var finalUrl = resolved || inputUrl;

    // If we didn't find cached data with the input URL, try with the resolved URL
    if (!hasCachedFallback && finalUrl !== inputUrl) {
      cached = rpt_lookupRawArticleData_(finalUrl);
      hasCachedFallback = cached && (
        (cached.llmSummary && cached.llmSummary.length > 30) ||
        (cached.llmReasons && cached.llmReasons.length > 30) ||
        (cached.title && cached.theme)
      );
    }

    articleCtx.push({
      inputUrl: inputUrl,
      finalUrl: finalUrl,
      cached: cached,
      hasCachedFallback: hasCachedFallback,
      article: null,      // filled in phase 2
      textUsable: false    // filled in phase 2
    });
  }

  // ═══════════════════════════════════════════════════════════════════════
  // PHASE 2: Parallel direct fetch via UrlFetchApp.fetchAll()
  // ─────────────────────────────────────────────────────────────────────
  // This is the critical fix: UrlFetchApp.fetch() has a hard ~60s timeout
  // per request that cannot be reduced. Sequential fetching of 5 articles
  // from blocked sites (Akamai/Cloudflare) wastes 300s+ and exceeds the
  // GAS 6-min limit. fetchAll() runs all requests in parallel — 5 articles
  // in ~60s instead of ~300s.
  // ═══════════════════════════════════════════════════════════════════════
  rpt_setProgress_("fetch", "Fetching all " + total + " articles in parallel…");

  var fetchRequests = articleCtx.map(function(ctx) {
    return {
      url: ctx.finalUrl,
      method: "get",
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": BROWSER_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-GB,en;q=0.9",
        "Cache-Control": "no-cache"
      }
    };
  });

  var fetchResponses = [];
  try {
    fetchResponses = UrlFetchApp.fetchAll(fetchRequests);
  } catch (e) {
    Logger.log("rpt_buildTopicsFromLinks_: fetchAll failed: " + (e.message || e));
    // Fall back to empty responses — will be handled per-article below
    for (var fi = 0; fi < total; fi++) fetchResponses.push(null);
  }

  rpt_setProgress_("fetch", "Parallel fetch complete — processing " + total + " responses…");

  // Parse each response into article meta objects
  for (var pi = 0; pi < articleCtx.length; pi++) {
    var ctx = articleCtx[pi];
    var resp = fetchResponses[pi];
    var directHtml = "";
    var directCode = 0;

    try {
      if (resp) {
        directCode = resp.getResponseCode();
        directHtml = resp.getContentText() || "";
      }
    } catch (e) {
      Logger.log("rpt_buildTopicsFromLinks_: response parse error for " + ctx.finalUrl + ": " + (e.message || e));
    }

    var fetchGood = directCode < 400 && directHtml.length > 200 && !isBlockedArticleText_(directHtml);

    if (fetchGood) {
      // Parse article meta from fetched HTML (same logic as fetchArticleMeta_)
      ctx.article = rpt_parseArticleFromHtml_(directHtml, ctx.finalUrl);
      ctx.article.fetchSource = "direct";
      ctx.textUsable = ctx.article.text && ctx.article.text.length >= 80;
    } else {
      // Direct fetch failed — try scraping API sequentially (only if time permits
      // and we don't have cached data to fall back on)
      if (!ctx.hasCachedFallback && remainingMs() > 60000) {
        rpt_setProgress_("fetch", "Direct fetch failed for article " + (pi + 1) + "/" + total + " — trying scraping API…");
        try {
          var scrapingResult = fetchViaScrapingApi_(ctx.finalUrl);
          if (scrapingResult && scrapingResult.html && scrapingResult.html.length > 200
              && !isBlockedArticleText_(scrapingResult.html)) {
            ctx.article = rpt_parseArticleFromHtml_(scrapingResult.html, ctx.finalUrl);
            ctx.article.fetchSource = "scrapingapi";
            ctx.textUsable = ctx.article.text && ctx.article.text.length >= 80;
          }
        } catch (e) {
          Logger.log("rpt_buildTopicsFromLinks_: scraping fallback error: " + (e.message || e));
        }
      }

      // If still no article, build from whatever we have
      if (!ctx.article) {
        if (directHtml.length > 200) {
          // Use the blocked/partial HTML — might still have title/OG image
          ctx.article = rpt_parseArticleFromHtml_(directHtml, ctx.finalUrl);
          ctx.article.fetchSource = "direct-partial";
        } else {
          ctx.article = {
            url: ctx.finalUrl,
            title: "Untitled",
            description: "",
            ogImage: "",
            siteName: "",
            text: "",
            fetchSource: "none"
          };
        }
      }
    }

    // Sanitize article fields
    ctx.article.url = (ctx.article.url || ctx.finalUrl || ctx.inputUrl || "").trim();
    if (isBadPublisherCandidate_(ctx.article.url)) ctx.article.url = ctx.finalUrl;
    ctx.article.title = safeTitle_(ctx.article.title, ctx.article.url);
    ctx.article.description = safeTextSnippet_(ctx.article.description, 600);
    ctx.article.text = safeTextSnippet_(ctx.article.text, 12000);
    ctx.article.ogImage = (ctx.article.ogImage || "").trim();

    // Fall back to cached sheet data if fetch didn't yield usable text
    if (!ctx.textUsable && ctx.hasCachedFallback) {
      var c = ctx.cached;
      ctx.article.llmSummary = c.llmSummary || "";
      ctx.article.llmReasons = c.llmReasons || "";
      ctx.article.keywords = c.keywords || "";
      if (!ctx.article.title || ctx.article.title === "Untitled") {
        ctx.article.title = safeTitle_(c.title || "Untitled", ctx.finalUrl);
      }
      if (!ctx.article.siteName) ctx.article.siteName = c.source || "";
      if (!ctx.article.theme) ctx.article.theme = c.theme || "";
      if (!ctx.article.poi) ctx.article.poi = c.poi || "";
    }
  }

  // ═══════════════════════════════════════════════════════════════════════
  // PHASE 3: AI summaries + topic assembly (sequential per article)
  // ═══════════════════════════════════════════════════════════════════════
  for (var ai_i = 0; ai_i < articleCtx.length; ai_i++) {
    var idx = ai_i + 1;
    var ctx2 = articleCtx[ai_i];

    // Time budget guard
    if (remainingMs() < 15000 && topics.length >= 3) {
      rpt_setProgress_("done", "Time budget reached — returning " + topics.length + "/" + total + " topics");
      Logger.log("rpt_buildTopicsFromLinks_: time budget reached after " + topics.length + " topics (" + Math.round((Date.now() - pipelineT0) / 1000) + "s)");
      break;
    }

    try {
      var a = ctx2.article;
      var textUsable = ctx2.textUsable;

      // Determine extraction status for preview badge
      var extractionStatus = textUsable ? "full-text"
        : ctx2.hasCachedFallback ? "cached"
        : "fallback";
      var extractionDetail = textUsable
        ? (a.fetchSource || "direct") + " — " + (a.text ? a.text.length : 0) + " chars"
        : ctx2.hasCachedFallback ? "Fetch failed — using cached LLM data from sheet"
        : "No text available — generic summary";

      // AI
      rpt_setProgress_("ai", "AI summary " + idx + "/" + total + "…");
      var sectionTitle = generateAiTopicHeader_(a);
      var aiBits = generateAiBits_(a, sectionTitle);

      // optional PDF (offline article replica) — skip if time is tight
      var pdfUrl = "";
      if (includePdf && typeof pdf_makeArticlePdf_ === "function" && remainingMs() > 30000) {
        rpt_setProgress_("pdf", "Generating PDF " + idx + "/" + total + "…");
        try {
          pdfUrl = rpt_makeArticlePdfFromUrl_(ctx2.finalUrl) || "";
        } catch (e) {
          pdfUrl = "";
        }
      }

      topics.push({
        topicNo: idx,
        title: a.title,
        relevance20: aiBits.relevance20,
        summaryHtml: aiBits.summaryHtml,
        imageUrl: a.ogImage || "",
        pdfUrl: pdfUrl,
        articleUrl: a.url,
        sourceName: a.siteName || "",
        sectionTitle: sectionTitle,
        extractionStatus: extractionStatus,
        extractionDetail: extractionDetail
      });

    } catch (articleErr) {
      Logger.log("rpt_buildTopicsFromLinks_: article " + idx + "/" + total + " failed: " + (articleErr.message || articleErr));
      rpt_setProgress_("fetch", "Article " + idx + "/" + total + " failed — skipping…");

      var fallbackTitle = "Article unavailable";
      try {
        var fbCached = ctx2.cached || rpt_lookupRawArticleData_(ctx2.inputUrl);
        if (fbCached && fbCached.title) fallbackTitle = fbCached.title;
      } catch (_) { /* ignore */ }

      topics.push({
        topicNo: idx,
        title: fallbackTitle,
        relevance20: fallbackRelevance20_(),
        summaryHtml: escapeHtml_("This article could not be processed during report generation. Please try regenerating the report or replacing this article."),
        imageUrl: "",
        pdfUrl: "",
        articleUrl: ctx2.inputUrl,
        sourceName: "",
        sectionTitle: "Other Labour Markets",
        extractionStatus: "error",
        extractionDetail: "Processing failed: " + (articleErr.message || String(articleErr))
      });
    }
  }

  if (topics.length < 3) {
    throw new Error("Only " + topics.length + " of " + total + " articles could be processed. Please try again or select different articles.");
  }

  rpt_setProgress_("done", "Complete — " + topics.length + " topics built (" + Math.round((Date.now() - pipelineT0) / 1000) + "s)");
  return topics;
}

/**
 * Parse article meta from raw HTML (same logic as fetchArticleMeta_ but
 * without the HTTP fetch — used after fetchAll() returns responses).
 */
function rpt_parseArticleFromHtml_(html, baseUrl) {
  if (!html || html.length < 200) {
    return { url: baseUrl, title: "Untitled", description: "", ogImage: "", siteName: "", text: "" };
  }

  var ogTitle = match_(html, /<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["'][^>]*>/i);
  var titleTag = match_(html, /<title[^>]*>([^<]+)<\/title>/i);
  var title = cleanText_(ogTitle || titleTag || "Untitled");

  var imageCandidates = extractImageCandidates_(html);
  var ogImage = imageCandidates.length ? resolveUrl_(imageCandidates[0], baseUrl) : "";

  var desc = match_(html, /<meta[^>]+name=["']description["'][^>]+content=["']([^"']+)["'][^>]*>/i)
          || match_(html, /<meta[^>]+property=["']og:description["'][^>]+content=["']([^"']+)["'][^>]*>/i);

  var siteName = cleanText_(
    match_(html, /<meta[^>]+property=["']og:site_name["'][^>]+content=["']([^"']+)["'][^>]*>/i) || ""
  );

  var bodyText = extractReadableText_(html);

  return {
    url: baseUrl,
    title: title,
    description: cleanText_(desc || ""),
    ogImage: ogImage || "",
    siteName: siteName,
    text: bodyText
  };
}

function rpt_parseLinks_(linksText) {
  const maxN = rpt_getMaxReportLinks_();

  return (linksText || "")
    .split("\n")
    .map(s => String(s || "").trim())
    .filter(Boolean)
    .slice(0, maxN);
}

function rpt_getMaxReportLinks_() {
  try {
    if (typeof MAX_REPORT_LINKS !== "undefined") {
      const n = Number(MAX_REPORT_LINKS);
      if (!isNaN(n) && n > 0) return Math.min(20, Math.floor(n));
    }
  } catch (e) {}
  return 5;
}

/* =========================================================================
 * Article meta fetch wrapper + sanitisation
 * ========================================================================= */

function rpt_fetchArticleMetaSafe_(finalUrl, inputUrl, fetchOpts) {
  let a;
  try {
    a = fetchArticleMeta_(finalUrl, fetchOpts); // dependency elsewhere
  } catch (e) {
    a = { url: finalUrl, title: "Untitled", description: "", ogImage: "", siteName: "", text: "" };
  }

  // Ensure we have a sane URL
  a.url = (a.url || finalUrl || inputUrl || "").trim();
  if (isBadPublisherCandidate_(a.url)) {
    a.url = finalUrl;
    a.title = a.title || "Untitled";
    a.description = "";
    a.text = "";
    a.ogImage = "";
  }

  // Sanitize fields so we never display binary junk
  a.title = safeTitle_(a.title, a.url);
  a.description = safeTextSnippet_(a.description, 600);
  a.text = safeTextSnippet_(a.text, 12000);
  a.ogImage = (a.ogImage || "").trim();
  a.fetchSource = a.fetchSource || "";

  return a;
}

/* =========================================================================
 * Optional: PDF helper (offline article replica)
 * ========================================================================= */

function rpt_makeArticlePdfFromUrl_(articleUrl) {
  if (!articleUrl) return "";
  if (typeof pdf_makeArticlePdf_ !== "function") return "";

  const opts = (typeof pdf_defaultEmailOpts_ === "function")
    ? pdf_defaultEmailOpts_()
    : {};

  const res = pdf_makeArticlePdf_(articleUrl, opts);
  if (!res) return "";
  if (res.fileUrl) return res.fileUrl;
  if (!res.pdfBlob) return "";

  const pdfName = res.pdfName || "Article.pdf";
  let file;

  if (typeof PDF_FOLDER_ID !== "undefined" &&
      PDF_FOLDER_ID &&
      PDF_FOLDER_ID !== "PASTE_PDF_FOLDER_ID_HERE") {
    file = DriveApp.getFolderById(PDF_FOLDER_ID).createFile(res.pdfBlob.setName(pdfName));
  } else {
    file = DriveApp.createFile(res.pdfBlob.setName(pdfName));
  }

  return file.getUrl();
}

/* =========================================================================
 * 1) Google News resolver (robust)
 * ========================================================================= */

/**
 * Resolve Google News wrapper URL to the actual publisher URL.
 * opts.timeBudgetMs — max wall-clock ms for the entire resolution (default: unlimited).
 *   When a budget is set, expensive network tiers (batchexecute, redirect hops,
 *   HTML scraping) are skipped once the budget is exhausted.  The cheap token-
 *   decode tier always runs because it is pure parsing with no network I/O.
 */
function resolveUrlIfGoogleNews_(url, opts) {
  if (!url) return "";

  const u = String(url).trim();
  if (!isGoogleNewsWrapper_(u)) return u;

  var o = opts || {};
  var hasBudget = typeof o.timeBudgetMs === "number" && o.timeBudgetMs > 0;
  var t0 = hasBudget ? Date.now() : 0;
  var budgetLeft = function () { return hasBudget ? Math.max(0, o.timeBudgetMs - (Date.now() - t0)) : Infinity; };

  // Tier 0 (cheap, no network): decode token from the URL itself
  const token = extractGoogleNewsToken_(u);
  if (token) {
    const decoded = decodeGoogleNewsTokenToUrl_(token);
    if (isGoodResolvedPublisherUrl_(decoded)) return decoded;
  }

  // Tier 1: c-wiz[data-p] + batchexecute rpcid=Fbv4je
  if (budgetLeft() > 5000) {
    const viaBatch = tryResolveGoogleNewsViaBatchexecute_(u);
    if (isGoodResolvedPublisherUrl_(viaBatch)) return viaBatch;
  }

  // Tier 2: redirect hops (up to 6 hops × 15s each — skip if budget tight)
  if (budgetLeft() > 5000) {
    var maxHops = hasBudget ? Math.min(3, Math.floor(budgetLeft() / 8000)) : 6;
    if (maxHops > 0) {
      const byRedirect = resolveByRedirectHops_(u, maxHops);
      if (isGoodResolvedPublisherUrl_(byRedirect)) return byRedirect;
    }
  }

  // Tier 3: HTML sniffing (20s fetch — skip if budget tight)
  if (budgetLeft() > 5000) {
    const scraped = scrapePublisherFromWrapperHtml_(u);
    if (isGoodResolvedPublisherUrl_(scraped)) return scraped;
  }

  return u;
}

function isGoogleNewsWrapper_(u) {
  const s = String(u || "").toLowerCase();
  return (
    s.includes("news.google.com/rss/articles/") ||
    s.includes("news.google.com/articles/") ||
    s.includes("news.google.com/read/") ||
    s.includes("news.google.com/rss/")
  );
}

/**
 * ✅ StackOverflow method (ported to Apps Script)
 */
function tryResolveGoogleNewsViaBatchexecute_(googleNewsUrl) {
  try {
    const resp = UrlFetchApp.fetch(googleNewsUrl, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": "Mozilla/5.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
      },
      timeout: 20000
    });

    const code = resp.getResponseCode();
    if (code < 200 || code >= 400) return "";

    const html = resp.getContentText() || "";

    // Extract c-wiz[data-p]
    const m = html.match(/<c-wiz[^>]+data-p="([^"]+)"/i);
    if (!m || !m[1]) return "";

    const dataP = decodeHtmlEntities_(m[1]);

    // Convert special payload into valid JSON
    const jsonStr = dataP.replace("%.@.", '["garturlreq",');
    let obj = JSON.parse(jsonStr);

    // obj[:-6] + obj[-2:]
    if (Array.isArray(obj)) obj = obj.slice(0, -6).concat(obj.slice(-2));

    const fReq = JSON.stringify([
      [["Fbv4je", JSON.stringify(obj), "null", "generic"]]
    ]);

    const post = UrlFetchApp.fetch("https://news.google.com/_/DotsSplashUi/data/batchexecute", {
      method: "post",
      muteHttpExceptions: true,
      followRedirects: true,
      contentType: "application/x-www-form-urlencoded;charset=UTF-8",
      headers: { "User-Agent": "Mozilla/5.0" },
      payload: { "f.req": fReq },
      timeout: 20000
    });

    const t = String(post.getContentText() || "");
    const cleaned = t.replace(/^\)\]\}'\s*/, "");
    const outer = JSON.parse(cleaned);

    const innerStr = outer && outer[0] && outer[0][2] ? outer[0][2] : "";
    if (!innerStr) return "";

    const inner = JSON.parse(innerStr);
    const articleUrl = inner && inner[1] ? String(inner[1]) : "";
    if (isGoodResolvedPublisherUrl_(articleUrl)) return articleUrl;

    return "";
  } catch (e) {
    return "";
  }
}

function extractGoogleNewsToken_(u) {
  let m = String(u).match(/\/rss\/articles\/([^?]+)/i);
  if (m && m[1]) return m[1];

  m = String(u).match(/\/articles\/([^?]+)/i);
  if (m && m[1]) return m[1];

  return "";
}

function decodeGoogleNewsTokenToUrl_(token) {
  try {
    const bytes = Utilities.base64DecodeWebSafe(token);
    const bin = Utilities.newBlob(bytes).getDataAsString("ISO-8859-1");

    const urls = extractAllHttpUrlsFromBinary_(bin);
    const best = pickBestPublisherUrl_(urls);
    return best || "";
  } catch (e) {
    return "";
  }
}

function extractAllHttpUrlsFromBinary_(bin) {
  const out = [];
  if (!bin) return out;

  const re = /https?:\/\/[^\s"'<>\\\u0000\u0001\u001f]+/g;
  let m;

  while ((m = re.exec(bin)) !== null) {
    let u = m[0];
    u = u.replace(/[^\x20-\x7E]+$/g, "").trim();
    u = u.split("\u0000")[0].split("\u001f")[0].split("\u0001")[0].trim();
    if (u.startsWith("http")) out.push(u);
  }

  return Array.from(new Set(out));
}

function pickBestPublisherUrl_(urls) {
  if (!urls || !urls.length) return "";

  const good = urls.filter(isGoodResolvedPublisherUrl_);
  if (!good.length) return "";

  good.sort((a, b) => b.length - a.length);
  return good[0];
}

function resolveByRedirectHops_(startUrl, maxHops) {
  let cur = startUrl;

  for (let i = 0; i < maxHops; i++) {
    const res = UrlFetchApp.fetch(cur, {
      followRedirects: false,
      muteHttpExceptions: true,
      headers: { "User-Agent": "Mozilla/5.0" },
      timeout: 15000
    });

    const code = res.getResponseCode();
    const headers = res.getAllHeaders ? res.getAllHeaders() : {};
    const loc = headers.Location || headers.location || "";

    if ((code === 301 || code === 302 || code === 303 || code === 307 || code === 308) && loc) {
      const next = absolutizeUrl_(cur, loc);
      if (isBadPublisherCandidate_(next)) return startUrl;
      cur = next;
      continue;
    }

    return cur;
  }

  return cur;
}

function scrapePublisherFromWrapperHtml_(u) {
  try {
    const res = UrlFetchApp.fetch(u, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": "Mozilla/5.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
      },
      timeout: 20000
    });

    const body = res.getContentText() || "";

    let m = body.match(/data-n-au="([^"]+)"/i);
    if (m && m[1]) {
      const candidate = decodeHtmlEntities_(m[1]);
      if (isGoodResolvedPublisherUrl_(candidate)) return candidate;
    }

    m = body.match(/https?:\/\/www\.google\.com\/url\?[^"']*url=([^&"']+)/i);
    if (m && m[1]) {
      const candidate = decodeURIComponent(m[1]);
      if (isGoodResolvedPublisherUrl_(candidate)) return candidate;
    }

    // Prefer URLs from <a href="..."> tags — these are actual links, not namespace URIs
    const aHrefs = body.match(/<a[^>]+href=["'](https?:\/\/[^"']+)["']/gi) || [];
    for (let i = 0; i < aHrefs.length; i++) {
      const hm = aHrefs[i].match(/href=["'](https?:\/\/[^"']+)["']/i);
      if (hm && hm[1] && isGoodResolvedPublisherUrl_(hm[1])) return hm[1];
    }

    // Last resort: scan all URLs, but skip xmlns/namespace patterns
    const all = body.match(/https?:\/\/[^"' <>\]]+/g) || [];
    const publisher = all.find(function (href) {
      return isGoodResolvedPublisherUrl_(href) && !isNamespaceOrSpecUrl_(href);
    });
    return publisher || "";
  } catch (e) {
    return "";
  }
}

function absolutizeUrl_(base, maybeRelative) {
  if (!maybeRelative) return base;
  if (/^https?:\/\//i.test(maybeRelative)) return maybeRelative;

  const m = String(base).match(/^(https?:\/\/[^\/]+)/i);
  const origin = m ? m[1] : "";
  if (maybeRelative.startsWith("/")) return origin + maybeRelative;
  return origin + "/" + maybeRelative;
}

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

/* ----------------------------
 * Candidate filtering
 * ---------------------------- */

function isGoodPublisherCandidate_(u) {
  return u && String(u).startsWith("http") && !isBadPublisherCandidate_(u);
}

function isGoodResolvedPublisherUrl_(u) {
  if (!isGoodPublisherCandidate_(u)) return false;
  const s = String(u || "").toLowerCase();

  // Google News wrappers sometimes expose stylesheet/font assets alongside article links.
  // Exclude these only for resolver candidate selection (not for accepting input links).
  if (s.includes("fonts.googleapis.com") || s.includes("fonts.gstatic.com")) return false;

  // W3C namespace / spec URLs (SVG, XHTML, MathML etc.) appear in HTML attributes
  // like xmlns="http://www.w3.org/2000/svg" and must never be treated as publisher URLs.
  if (s.includes("w3.org")) return false;
  if (s.includes("schema.org")) return false;
  if (s.includes("purl.org")) return false;
  if (s.includes("ogp.me")) return false;
  if (s.includes("xmlns.com")) return false;

  // Other common non-article domains found in Google News wrapper pages
  if (s.includes("googleapis.com")) return false;
  if (s.includes("accounts.google.com")) return false;
  if (s.includes("play.google.com")) return false;
  if (s.includes("support.google.com")) return false;
  if (s.includes("policies.google.com")) return false;

  return true;
}

function isNamespaceOrSpecUrl_(u) {
  var s = String(u || "").toLowerCase();
  return (
    s.includes("w3.org") ||
    s.includes("schema.org") ||
    s.includes("purl.org") ||
    s.includes("ogp.me") ||
    s.includes("xmlns.com") ||
    s.includes("rdfs.org")
  );
}

function isBadPublisherCandidate_(u) {
  const s = String(u || "").toLowerCase();
  if (!s) return true;

  if (s.includes("news.google.com")) return true;

  if (s.includes("lh3.googleusercontent.com") || s.includes("lh4.googleusercontent.com") || s.includes("lh5.googleusercontent.com")) return true;
  if (s.includes("gstatic.com")) return true;

  if (s.includes("google-analytics.com")) return true;
  if (s.includes("googletagmanager.com")) return true;
  if (s.includes("doubleclick.net")) return true;
  if (s.includes("googlesyndication.com")) return true;
  if (s.includes("adservice.google.com")) return true;

  if (s.match(/\.(png|jpg|jpeg|webp|gif|bmp|svg)(\?|#|$)/)) return true;
  if (s.match(/\.(js|css|json|xml|txt|map)(\?|#|$)/)) return true;

  if (s.includes("=w16") || s.includes("=w32") || s.includes("=w64")) return true;

  return false;
}

/* =========================================================================
 * 2) AI generation (robust JSON + safe rendering)
 * ========================================================================= */

function generateAiBits_(article, themeLabel) {
  const rawSource = rpt_buildArticleSourceText_(article);
  const sourceText = cleanForModel_(rawSource).slice(0, 9000);
  const theme = String(themeLabel || "").trim();

  if (!sourceText || sourceText.length < 80 || isBlockedArticleText_(sourceText)) {
    // Try to generate from cached LLM data before falling back to generic
    const cachedSummary = String(article.llmSummary || "").trim();
    const cachedReasons = String(article.llmReasons || "").trim();
    const cachedKeywords = String(article.keywords || "").trim();

    // Build combined context from all available sheet data
    var cachedContext = cachedSummary;
    if (cachedReasons && cachedReasons.length > 10) {
      cachedContext = cachedContext
        ? cachedContext + "\n\nScoring reasons: " + cachedReasons
        : "Scoring reasons: " + cachedReasons;
    }
    if (cachedKeywords) {
      cachedContext = (cachedContext || "") + "\nKeywords: " + cachedKeywords;
    }

    if (cachedContext && cachedContext.length > 30) {
      const rewritten = rpt_rewriteCachedSummary_(article, cachedContext, theme);
      if (rewritten) return rewritten;
    }
    return fallbackAi_(article);
  }

  const prompt = `
You are writing a short FutureScans-style article write-up for a MOM Singapore weekly brief.

Given the article:
THEME: ${theme || "Unknown"}
TITLE: ${article.title}
URL: ${article.url}
TEXT (may be partial): ${sourceText}

Return STRICT JSON only with:
{
  "relevance20": "One sentence, 30–40 words, starting with 'This article', stating what it covers with a workforce/manpower lens.",
  "summary80": "One paragraph, 80–90 words, covering what is happening, who is affected, what mechanisms or policies are involved, and the key workforce implications. No bullets.",
  "boldPhrases": ["1-2 short phrases to bold inside summary80 (must appear verbatim in summary80)"]
}

Rules:
- Output JSON only (no markdown fences, no commentary).
- Use double quotes for JSON keys/strings.
- Do not invent statistics.
- Keep it policy/workforce focused (labour supply, participation, skills, wages, hiring, mobility, productivity, job quality, inclusion, employer constraints, training pathways).
- Use clear, neutral, professional UK English.
- No recommendations or moralising.
- Avoid partisan/political framing unless essential to the policy signal.
- Use proper terms in full on first mention (e.g., Science, Technology, Engineering, and Mathematics (STEM)).
`.trim();

  let raw = "";
  try {
    raw = aiGenerateJson_(prompt, { model: getAiTextModel_(getAiProvider_()) });
  } catch (e) {
    return fallbackAi_(article);
  }

  let obj;
  try {
    obj = safeJsonParse_(raw);
  } catch (e) {
    console.log("AI JSON parse failed:", e && e.message ? e.message : e);
    console.log("RAW AI OUTPUT (first 800 chars):", String(raw).slice(0, 800));
    return fallbackAi_(article);
  }

  let relevance20 = String(obj.relevance20 || "").trim();
  let summary80 = String(obj.summary80 || "").trim();
  const phrases = Array.isArray(obj.boldPhrases) ? obj.boldPhrases.slice(0, 2) : [];

  if (!relevance20) relevance20 = fallbackRelevance20_();
  if (!summary80) summary80 = safeTextSnippet_(article.description || article.text || "", 420);

  let summaryHtml = escapeHtml_(summary80);
  summaryHtml = summaryHtml.replace(/\*{2}([^*]+)\*{2}/g, "<b>$1</b>");

  phrases.forEach(p => {
    const phrase = String(p || "").trim();
    if (!phrase) return;

    const safePhrase = escapeHtml_(phrase);
    if (summaryHtml.includes(safePhrase)) {
      summaryHtml = summaryHtml.replace(safePhrase, `<b>${safePhrase}</b>`);
    }
  });

  return { relevance20, summaryHtml };
}

function isBlockedArticleText_(text) {
  const t = String(text || "").toLowerCase();
  if (!t) return false;
  if (t.includes("just a moment") && t.includes("enable javascript")) return true;
  if (t.includes("access denied")) return true;
  if (t.includes("cloudflare")) return true;
  if (t.includes("captcha")) return true;
  if (t.includes("verify you are human")) return true;
  if (t.includes("checking your browser")) return true;
  if (t.includes("please enable cookies") && t.length < 2000) return true;
  if (t.includes("_cf_chl")) return true;
  if (t.includes("turnstile") && t.includes("challenge")) return true;
  if (t.includes("ray id") && t.length < 2000) return true;
  if (t.includes("403 forbidden") && t.length < 1500) return true;
  if (t.includes("please verify") && t.includes("human")) return true;
  return false;
}

/* =========================================================================
 * 2b) Topic header classification
 * ========================================================================= */

function generateAiTopicHeader_(article) {
  const options = getReportTopicOptions_();
  const fallback = "Other Labour Markets";
  const sourceText = cleanForModel_(rpt_buildArticleSourceText_(article)).slice(0, 4000);
  const title = String(article.title || "").trim();

  if (!title && sourceText.length < 80) {
    return fallback;
  }

  const prompt = `
You are classifying a news article for a MOM Singapore FutureScans brief.

Choose the single best topic label from this list:
${options.map(o => `- ${o}`).join("\n")}

Article:
TITLE: ${title}
URL: ${article.url}
TEXT (may be partial): ${sourceText}

Return STRICT JSON only:
{ "topic": "one label from the list above" }

Rules:
- Output JSON only (no markdown fences).
- Use the label exactly as written in the list.
`.trim();

  try {
    const raw = aiGenerateJson_(prompt, { model: getAiTextModel_(getAiProvider_()) });
    const obj = safeJsonParse_(raw);
    const picked = String(obj.topic || "").trim();
    if (isReportTopicOption_(picked, options)) {
      return picked;
    }
  } catch (e) {
    // fall through to heuristic
  }

  const heuristic = classifyTopicHeuristic_(article, options);
  return heuristic || fallback;
}

function rpt_buildArticleSourceText_(article) {
  const longText = String(article?.text || "").trim();
  const shortText = String(article?.description || "").trim();
  if (longText && shortText) return `${longText}\n\n${shortText}`;
  return longText || shortText || "";
}

function getReportTopicOptions_() {
  return [
    "Jobs/ Employment and skills",
    "Minimum wage/ Low-wage workers",
    "Self-employed persons/ Platform workers",
    "Senior workers",
    "Retirement adequacy",
    "Migrant workers/ Foreign workers policy",
    "Women at work",
    "Union/ Labour movement",
    "Workplace safety and health/ Workplace injury",
    "Behaviour Insights",
    "Organisational culture/ Organisational health/ Work culture",
    "Hybrid working/ Remote working/ Flexible work arrangements",
    "Artificial intelligence/ Generative AI",
    "Tech/ Automation"
  ];
}

function isReportTopicOption_(value, options) {
  if (!value) return false;
  const v = String(value).trim().toLowerCase();
  return (options || []).some(opt => String(opt).trim().toLowerCase() === v);
}

function classifyTopicHeuristic_(article, options) {
  const text = `${article.title || ""} ${article.description || ""} ${article.text || ""}`.toLowerCase();
  const pick = label => (isReportTopicOption_(label, options) ? label : "");

  if (text.match(/\b(ai|artificial intelligence|generative ai|llm|chatgpt)\b/)) {
    return pick("Artificial intelligence/ Generative AI");
  }
  if (text.match(/\b(automation|robotics|automated|autonomous|digitisation|digitalization|technology|tech)\b/)) {
    return pick("Tech/ Automation");
  }
  if (text.match(/\b(remote|hybrid|flexible work|work from home|telework)\b/)) {
    return pick("Hybrid working/ Remote working/ Flexible work arrangements");
  }
  if (text.match(/\b(behaviour|behavioral|behavioural|nudges?|insight)\b/)) {
    return pick("Behaviour Insights");
  }
  if (text.match(/\b(culture|organisational|organizational|workplace culture)\b/)) {
    return pick("Organisational culture/ Organisational health/ Work culture");
  }
  if (text.match(/\b(safety|injury|accident|osha|wsq|workplace safety)\b/)) {
    return pick("Workplace safety and health/ Workplace injury");
  }
  if (text.match(/\b(union|labour movement|labor movement|collective bargaining)\b/)) {
    return pick("Union/ Labour movement");
  }
  if (text.match(/\b(women|female|gender)\b/)) {
    return pick("Women at work");
  }
  if (text.match(/\b(migrant|foreign worker|work permit|s pass|employment pass)\b/)) {
    return pick("Migrant workers/ Foreign workers policy");
  }
  if (text.match(/\b(retirement|pension|cpf|elderly|aged|older workers)\b/)) {
    return pick("Retirement adequacy");
  }
  if (text.match(/\b(senior worker|older worker|ageing workforce|aging workforce)\b/)) {
    return pick("Senior workers");
  }
  if (text.match(/\b(self-employed|self employed|platform worker|gig worker|freelancer)\b/)) {
    return pick("Self-employed persons/ Platform workers");
  }
  if (text.match(/\b(minimum wage|low-wage|low wage|workfare)\b/)) {
    return pick("Minimum wage/ Low-wage workers");
  }
  if (text.match(/\b(job|employment|skills|training|reskilling|upskilling|labour market|labor market)\b/)) {
    return pick("Jobs/ Employment and skills");
  }

  return "";
}

function safeJsonParse_(raw) {
  if (!raw) throw new Error("Empty model response.");

  let t = String(raw).trim().replace(/```json|```/g, "").trim();

  try { return JSON.parse(t); } catch (e) {}

  const start = t.indexOf("{");
  const end = t.lastIndexOf("}");
  if (start >= 0 && end > start) {
    const candidate = t.slice(start, end + 1).trim();
    try { return JSON.parse(candidate); } catch (e) {}
  }

  let repaired = t
    .replace(/[“”]/g, '"')
    .replace(/[‘’]/g, "'")
    .replace(/,\s*}/g, "}")
    .replace(/,\s*]/g, "]");

  const s2 = repaired.indexOf("{");
  const e2 = repaired.lastIndexOf("}");
  if (s2 >= 0 && e2 > s2) repaired = repaired.slice(s2, e2 + 1).trim();

  return JSON.parse(repaired);
}

/**
 * Rewrite a cached LLM summary into report format (relevance20 + summary80).
 * Returns {relevance20, summaryHtml} or null if AI rewrite fails.
 */
function rpt_rewriteCachedSummary_(article, cachedContext, theme) {
  const title = String(article.title || "").trim();
  const poi = String(article.poi || "").trim();
  const prompt = `
You are writing a short FutureScans-style article write-up for a MOM Singapore weekly brief.
The original article could not be fetched, but previous AI analysis data is available.

THEME: ${theme || "Unknown"}${poi ? "\nPOINT OF INTEREST: " + poi : ""}
TITLE: ${title}
URL: ${article.url || ""}
AVAILABLE CONTEXT:
${cachedContext}

Using the context above as your source, return STRICT JSON only with:
{
  "relevance20": "One sentence, 30–40 words, starting with 'This article', stating what it covers with a workforce/manpower lens.",
  "summary80": "One paragraph, 80–90 words, covering what is happening, who is affected, what mechanisms or policies are involved, and the key workforce implications. No bullets.",
  "boldPhrases": ["1-2 short phrases to bold inside summary80 (must appear verbatim in summary80)"]
}

Rules:
- Output JSON only (no markdown fences, no commentary).
- Use double quotes for JSON keys/strings.
- Do not invent statistics beyond what the context states.
- Use clear, neutral, professional UK English.
- If the context is sparse, focus on the theme and title to craft a relevant summary.
`.trim();

  try {
    var raw = aiGenerateJson_(prompt, { model: getAiTextModel_(getAiProvider_()) });
    var obj = safeJsonParse_(raw);
    if (!obj) throw new Error("parse failed");

    var relevance20 = String(obj.relevance20 || "").trim() || fallbackRelevance20_();
    var summary80 = String(obj.summary80 || "").trim();
    if (!summary80) throw new Error("empty summary");

    var summaryHtml = escapeHtml_(summary80);
    var phrases = Array.isArray(obj.boldPhrases) ? obj.boldPhrases.slice(0, 2) : [];
    phrases.forEach(function(p) {
      var phrase = String(p || "").trim();
      if (!phrase) return;
      var safePhrase = escapeHtml_(phrase);
      if (summaryHtml.includes(safePhrase)) {
        summaryHtml = summaryHtml.replace(safePhrase, "<b>" + safePhrase + "</b>");
      }
    });

    return { relevance20: relevance20, summaryHtml: summaryHtml };
  } catch (e) {
    Logger.log("rpt_rewriteCachedSummary_ AI failed, using cached context directly: " + e);
    // Direct fallback: use cached context as-is (strip scoring metadata for display)
    var displayText = String(cachedContext || "").replace(/^Scoring reasons:\s*/i, "").trim();
    displayText = displayText.replace(/\nKeywords:.*$/i, "").trim();
    return {
      relevance20: fallbackRelevance20_(),
      summaryHtml: escapeHtml_(safeTextSnippet_(displayText || cachedContext, 420))
    };
  }
}

function fallbackAi_(article) {
  const relevance20 = fallbackRelevance20_();

  // Prefer cached LLM summary over description/text snippet
  const cachedSummary = String(article.llmSummary || "").trim();
  if (cachedSummary.length > 30) {
    return {
      relevance20,
      summaryHtml: escapeHtml_(safeTextSnippet_(cachedSummary, 420))
    };
  }

  // Try LLM reasons if no summary available
  const cachedReasons = String(article.llmReasons || "").trim();
  if (cachedReasons.length > 30) {
    return {
      relevance20,
      summaryHtml: escapeHtml_(safeTextSnippet_(cachedReasons, 420))
    };
  }

  // Build from available metadata (title + theme + POI + keywords)
  const metaParts = [
    article.title && article.title !== "Untitled" ? article.title : "",
    article.theme ? "Theme: " + article.theme : "",
    article.poi ? "Point of Interest: " + article.poi : "",
    article.keywords ? "Keywords: " + article.keywords : ""
  ].filter(Boolean);

  if (metaParts.length >= 2) {
    return {
      relevance20,
      summaryHtml: escapeHtml_(metaParts.join(". ") + ".")
    };
  }

  const base = article.description
    ? safeTextSnippet_(article.description, 420)
    : safeTextSnippet_(article.text, 420);

  const summary = base || "Could not retrieve readable article text. If this is Google News, paste the publisher link if available.";
  return {
    relevance20,
    summaryHtml: escapeHtml_(summary)
  };
}

function fallbackRelevance20_() {
  return "This article covers a labour market development with implications for workforce planning, highlighting impacts on hiring, wages, job quality, and policy responses relevant to Singapore.";
}

/* =========================================================================
 * 3) Images (best-effort)
 * ========================================================================= */

function tryFetchImageBlob_(imgUrl) {
  if (!imgUrl) return null;

  try {
    const res = UrlFetchApp.fetch(imgUrl, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": "Mozilla/5.0",
        "Accept": "image/jpeg,image/png,image/gif,image/*;q=0.5,*/*;q=0.1"
      },
      timeout: 15000
    });

    const code = res.getResponseCode();
    if (code < 200 || code >= 300) return null;

    const blob = res.getBlob();
    const contentType = String(blob.getContentType() || "").toLowerCase();
    if (!contentType.startsWith("image/")) return null;

    const bytes = blob.getBytes();
    if (bytes && bytes.length > 2000 * 1024) return null;

    return blob;
  } catch (e) {
    // fall through to proxy
  }

  try {
    const proxyUrl = buildImageProxyUrl_(imgUrl);
    if (!proxyUrl) return null;

    const resp = UrlFetchApp.fetch(proxyUrl, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: { "User-Agent": "Mozilla/5.0" },
      timeout: 15000
    });

    const code = resp.getResponseCode();
    if (code < 200 || code >= 300) return null;

    const blob = resp.getBlob();
    const contentType = String(blob.getContentType() || "").toLowerCase();
    if (!contentType.startsWith("image/")) return null;

    const bytes = blob.getBytes();
    if (bytes && bytes.length > 2000 * 1024) return null;

    return blob;
  } catch (e2) {
    return null;
  }
}

function buildImageProxyUrl_(url) {
  const clean = String(url || "").trim();
  if (!clean) return "";
  const encoded = encodeURIComponent(clean);
  return `https://images.weserv.nl/?url=${encoded}&output=jpg`;
}

/* =========================================================================
 * 4) Rendering (UI preview blocks)
 * ========================================================================= */

function renderTopicBlock_(topicNo, title, relevance20, summaryHtml, imgUrl, pdfUrl, articleUrl) {
  const barColor = (topicNo % 2 === 0) ? "#FF7300" : "#002A7B";
  const linkStyle = "color:#1a73e8; text-decoration:underline;";

  const imgHtml = imgUrl
    ? `<img src="${escapeHtml_(imgUrl)}" style="width:220px; max-height:130px; object-fit:cover; border-radius:8px; border:1px solid #eee;" />`
    : `<div style="width:220px; height:130px; border-radius:8px; border:1px dashed #ccc; display:flex; align-items:center; justify-content:center; color:#777;">No image</div>`;

  const pdfLine = pdfUrl
    ? `<a style="${linkStyle}" href="${escapeHtml_(pdfUrl)}" target="_blank" rel="noopener">Article ${topicNo} – Offline PDF</a>`
    : `<span style="color:#a7afc0; font-size:12px;">PDF generation on hold (fast mode)</span>`;

  return `
  <div style="margin-bottom:18px; border:1px solid #eee;">
    <div style="background:${barColor}; color:#fff; padding:6px 10px; font-weight:bold;">
      &lt;Topic&gt;
    </div>

    <div style="padding:10px 12px;">
      <div style="font-weight:bold; margin-bottom:6px;">[${escapeHtml_(title)}]</div>

      <div style="margin:8px 0; color:#333;">
        ${escapeHtml_(relevance20)}
      </div>

      <div style="display:flex; gap:18px; align-items:flex-start; margin-top:10px;">
        <div style="flex:1; min-width:260px;">
          <div>${summaryHtml}</div>
          <div style="margin-top:12px;">
            Click <a style="${linkStyle}" href="${escapeHtml_(articleUrl)}" target="_blank" rel="noopener">here</a> to read more.
          </div>
        </div>

        <div style="width:240px;">
          ${imgHtml}
          <div style="margin-top:8px; font-size:12px; color:#333;">
            ${pdfLine}
          </div>
        </div>
      </div>
    </div>
  </div>`;
}

/* =========================================================================
 * 5) Text safety helpers
 * ========================================================================= */

function safeTitle_(title, url) {
  let t = String(title || "").trim();
  // Decode HTML entities that may come from RSS feeds or scraped HTML
  t = decodeHtmlEntities_(t);
  if (t && t.toLowerCase() !== "untitled") return t;

  try {
    const host = String(url || "").replace(/^https?:\/\//, "").split("/")[0];
    return host ? `Untitled (${host})` : "Untitled";
  } catch (e) {
    return "Untitled";
  }
}

function safeTextSnippet_(s, maxLen) {
  const cleaned = cleanForModel_(s);
  if (!cleaned) return "";
  return cleaned.length > maxLen ? cleaned.slice(0, maxLen) + "…" : cleaned;
}

function cleanForModel_(s) {
  if (!s) return "";
  let t = String(s);
  t = t.replace(/[^\x09\x0A\x0D\x20-\x7E]/g, " ");
  t = t.replace(/\s+/g, " ").trim();

  if (t.length < 20) return "";
  return t;
}

function escapeHtml_(s) {
  return (s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
