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
 * Public helper: build topics from user links
 * Returns array of topic objects:
 * { topicNo, title, relevance20, summaryHtml, imageUrl, pdfUrl, articleUrl, sectionTitle }
 * ========================================================================= */

function rpt_buildTopicsFromLinks_(linksText, opts) {
  const options = opts || {};
  const includePdf = !!options.includePdf;

  const links = rpt_parseLinks_(linksText);
  if (links.length < 3) throw new Error("Please provide at least 3 links.");

  // Cache topics so preview + email generation share the same fetch/AI results.
  // This prevents the second call (email) from re-fetching articles that may
  // get rate-limited or blocked, causing "Untitled (hostname)" fallbacks.
  var cache = CacheService.getScriptCache();
  var cacheKey = "rpt_topics_" + Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, String(linksText || "")
  ).map(function(b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, "0"); }).join("");

  if (!includePdf) {
    try {
      var cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (e) { /* cache miss or parse error — rebuild */ }
  }

  // Pre-resolve all Google News URLs in batch (single HTTP call instead of N)
  var batchResolved = resolveGoogleNewsUrlsBatch_(links);

  const topics = [];

  for (let i = 0; i < links.length; i++) {
    const idx = i + 1;
    const inputUrl = links[i];

    const resolved = batchResolved[inputUrl] || resolveUrlIfGoogleNews_(inputUrl);
    const finalUrl = resolved || inputUrl;

    // Look up stored article data as fallback for unresolved Google News URLs
    var storedData = null;
    if (isGoogleNewsWrapper_(finalUrl)) {
      storedData = rpt_lookupArticleByUrl_(inputUrl);
    }

    // fetch meta safely (storedData provides title/source fallback)
    const a = rpt_fetchArticleMetaSafe_(finalUrl, inputUrl, storedData);

    // AI
    const sectionTitle = generateAiTopicHeader_(a);
    const ai = generateAiBits_(a, sectionTitle);

    // optional PDF (offline article replica)
    let pdfUrl = "";
    if (includePdf && typeof pdf_makeArticlePdf_ === "function") {
      try {
        pdfUrl = rpt_makeArticlePdfFromUrl_(finalUrl) || "";
      } catch (e) {
        pdfUrl = "";
      }
    }

    topics.push({
      topicNo: idx,
      title: a.title,
      relevance20: ai.relevance20,
      summaryHtml: ai.summaryHtml,
      imageUrl: a.ogImage || "",
      pdfUrl: pdfUrl,
      articleUrl: a.url,
      sourceName: a.siteName || "",
      sectionTitle
    });
  }

  // Store in cache for 5 minutes (skip if PDFs included — blob data not serialisable)
  if (!includePdf) {
    try {
      var json = JSON.stringify(topics);
      if (json.length < 90000) cache.put(cacheKey, json, 300);
    } catch (e) { /* best-effort */ }
  }

  return topics;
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

function rpt_fetchArticleMetaSafe_(finalUrl, inputUrl, storedData) {
  let a;
  try {
    // Skip fetching if we know the URL is an unresolved Google News wrapper
    // (it will just return "Google News" metadata and waste time)
    if (isGoogleNewsWrapper_(finalUrl)) {
      a = { url: finalUrl, title: "", description: "", ogImage: "", siteName: "", text: "" };
    } else {
      a = fetchArticleMeta_(finalUrl); // dependency elsewhere
    }
  } catch (e) {
    a = { url: finalUrl, title: "Untitled", description: "", ogImage: "", siteName: "", text: "" };
  }

  // Ensure we have a sane URL
  a.url = (a.url || finalUrl || inputUrl || "").trim();
  if (isBadPublisherCandidate_(a.url)) {
    // If finalUrl is also bad (e.g. still a Google News wrapper), prefer inputUrl
    if (isBadPublisherCandidate_(finalUrl) && inputUrl && !isBadPublisherCandidate_(inputUrl)) {
      a.url = inputUrl;
    } else if (!isBadPublisherCandidate_(finalUrl)) {
      a.url = finalUrl;
    }

    // Use stored data from the Raw Articles sheet as fallback
    var sd = storedData || {};
    if (isGoogleNewsWrapper_(a.url) || isGoogleNewsWrapper_(finalUrl)) {
      a.title = sd.title || "Untitled";
      a.siteName = sd.source || a.siteName || "";
      if (sd.title) {
        Logger.log("rpt_fetchArticleMetaSafe_: using stored title for unresolved Google News URL: " + sd.title);
      } else {
        Logger.log("rpt_fetchArticleMetaSafe_: Google News URL not resolved (no stored title): " + (inputUrl || finalUrl));
      }
    } else {
      a.title = a.title || sd.title || "Untitled";
    }

    a.description = "";
    a.text = "";
    a.ogImage = "";
  }

  // Sanitize fields so we never display binary junk
  a.title = safeTitle_(a.title, a.url);
  a.description = safeTextSnippet_(a.description, 600);
  a.text = safeTextSnippet_(a.text, 12000);
  a.ogImage = (a.ogImage || "").trim();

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

function resolveUrlIfGoogleNews_(url) {
  if (!url) return "";

  var u = String(url).trim();
  if (!isGoogleNewsWrapper_(u)) return u;

  var token = extractGoogleNewsToken_(u);
  if (!token) return u;

  // --- Check cache first ---
  var cached = gnews_getCachedResolution_(token);
  if (cached) {
    Logger.log("resolveUrlIfGoogleNews_: cache hit -> " + cached);
    return cached;
  }

  // --- Strategy 1: Simple offline decode (fast, free, handles old-style tokens) ---
  var simple = decodeGoogleNewsTokenSimple_(token);
  if (simple.url) {
    Logger.log("resolveUrlIfGoogleNews_: resolved via simple decode -> " + simple.url);
    gnews_cacheResolution_(token, simple.url);
    return simple.url;
  }

  // --- Strategy 2: Complex offline decode (protobuf + regex fallback for edge cases) ---
  // Skip for new-style tokens — they don't embed the URL, so offline decode cannot work.
  if (!simple.isNewStyle) {
    var decoded = decodeGoogleNewsTokenToUrl_(token);
    if (isGoodResolvedPublisherUrl_(decoded)) {
      Logger.log("resolveUrlIfGoogleNews_: resolved via complex decode -> " + decoded);
      gnews_cacheResolution_(token, decoded);
      return decoded;
    }
  }

  // --- Strategy 3: batchexecute API (last resort — network call) ---
  // Required for new-style AU_yqL tokens; also last-chance fallback for old-style failures.
  var viaBatch = callBatchexecuteDirect_(token);
  if (isGoodResolvedPublisherUrl_(viaBatch)) {
    Logger.log("resolveUrlIfGoogleNews_: resolved via batchexecute -> " + viaBatch);
    gnews_cacheResolution_(token, viaBatch);
    return viaBatch;
  }

  Logger.log("resolveUrlIfGoogleNews_: ALL strategies failed for " + u);
  return u;
}

/**
 * Cache a resolved Google News token → URL mapping.
 * Uses CacheService with 6-hour TTL.
 */
function gnews_cacheResolution_(token, resolvedUrl) {
  try {
    var cache = CacheService.getScriptCache();
    var key = "gn_" + token.substring(0, 200);
    cache.put(key, resolvedUrl, 21600); // 6 hours
  } catch (e) { /* best-effort */ }
}

/**
 * Look up a cached resolution for a Google News token.
 * Returns the resolved URL or empty string if not cached.
 */
function gnews_getCachedResolution_(token) {
  try {
    var cache = CacheService.getScriptCache();
    var key = "gn_" + token.substring(0, 200);
    var val = cache.get(key);
    return val || "";
  } catch (e) { return ""; }
}

/**
 * Batch-resolve an array of URLs that may contain Google News wrappers.
 * Uses offline decode first, then batches all remaining unresolved tokens
 * into a single batchexecute call to minimize HTTP requests and avoid 429s.
 *
 * @param {string[]} urls - Array of article URLs (mix of Google News and regular)
 * @returns {Object} Map of { inputUrl: resolvedUrl } for Google News URLs that were resolved
 */
function resolveGoogleNewsUrlsBatch_(urls) {
  var result = {};
  if (!urls || !urls.length) return result;

  // Phase 1: Identify Google News URLs, check cache, try offline decode
  var needBatch = []; // { inputUrl, token }
  for (var i = 0; i < urls.length; i++) {
    var u = String(urls[i] || "").trim();
    if (!isGoogleNewsWrapper_(u)) continue;

    var token = extractGoogleNewsToken_(u);
    if (!token) continue;

    // Check cache
    var cached = gnews_getCachedResolution_(token);
    if (cached) {
      result[u] = cached;
      continue;
    }

    // Try offline decode (simple)
    var simple = decodeGoogleNewsTokenSimple_(token);
    if (simple.url) {
      result[u] = simple.url;
      gnews_cacheResolution_(token, simple.url);
      continue;
    }

    // Try offline decode (complex) — skip for new-style tokens
    if (!simple.isNewStyle) {
      var decoded = decodeGoogleNewsTokenToUrl_(token);
      if (isGoodResolvedPublisherUrl_(decoded)) {
        result[u] = decoded;
        gnews_cacheResolution_(token, decoded);
        continue;
      }
    }

    // Needs network resolution
    needBatch.push({ inputUrl: u, token: token });
  }

  // Phase 2: Batch-resolve all remaining tokens in a single HTTP call
  if (needBatch.length > 0) {
    var tokens = needBatch.map(function(item) { return item.token; });
    Logger.log("resolveGoogleNewsUrlsBatch_: batch-resolving " + tokens.length + " tokens in single request");

    var batchResults = callBatchexecuteDirectBatch_(tokens);

    for (var j = 0; j < needBatch.length; j++) {
      var item = needBatch[j];
      var resolved = batchResults[item.token] || "";
      if (resolved) {
        result[item.inputUrl] = resolved;
        gnews_cacheResolution_(item.token, resolved);
      }
    }
  }

  Logger.log("resolveGoogleNewsUrlsBatch_: resolved " + Object.keys(result).length + "/" + urls.length + " URLs");
  return result;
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
 * Convert /rss/articles/TOKEN URLs to /articles/TOKEN so we fetch the
 * HTML wrapper page (which contains c-wiz data attributes) instead of RSS/XML.
 */
function normalizeGoogleNewsToHtmlUrl_(u) {
  if (!u) return u;
  return String(u).replace(/\/rss\/articles\//i, "/articles/");
}

/**
 * Primary resolver: call batchexecute API directly with the article ID.
 *
 * Google News pages are JS-rendered SPAs — UrlFetchApp only gets a shell
 * without data-n-a-sg/ts or data-p attributes. So we skip the page fetch
 * entirely and call batchexecute with just the article ID + hardcoded params.
 *
 * If that fails, falls back to fetching the page and looking for any
 * usable attributes (sig/ts, data-p).
 */
function tryResolveGoogleNewsViaBatchexecute_(googleNewsUrl) {
  // Extract the article ID (base64 token) from the URL
  var articleId = extractGoogleNewsToken_(googleNewsUrl);
  if (!articleId) {
    Logger.log("tryResolveGoogleNewsViaBatchexecute_: could not extract article ID from " + googleNewsUrl);
    return "";
  }

  // --- Strategy 1: Direct batchexecute with article ID only (no page fetch) ---
  var direct = callBatchexecuteDirect_(articleId);
  if (isGoodResolvedPublisherUrl_(direct)) return direct;

  // NOTE: Page-based strategies (sig/ts extraction, data-p) are skipped.
  // Google News pages are JS-rendered SPAs — UrlFetchApp only gets a shell HTML
  // without data-n-a-sg/ts or data-p attributes, and the page fetch returns 429.

  Logger.log("tryResolveGoogleNewsViaBatchexecute_: direct batchexecute failed for " + googleNewsUrl);
  return "";
}

/**
 * Call batchexecute directly with just the article ID — no page fetch needed.
 * Uses hardcoded locale/config params that match Google News's internal API.
 */
function callBatchexecuteDirect_(articleId) {
  try {
    var innerPayload = buildBatchexecuteInnerPayload_(articleId);

    var fReq = JSON.stringify([
      [["Fbv4je", innerPayload, null, "generic"]]
    ]);

    var post = batchexecutePostWithRetry_("f.req=" + encodeURIComponent(fReq));
    if (!post) return "";

    var postCode = post.getResponseCode();
    Logger.log("callBatchexecuteDirect_: HTTP " + postCode + " for articleId " + articleId.slice(0, 30) + "...");

    return parseBatchexecuteResponse_(post);
  } catch (e) {
    Logger.log("callBatchexecuteDirect_ error: " + (e && e.message ? e.message : e));
    return "";
  }
}

/**
 * Build the inner garturlreq payload for a single article ID.
 */
function buildBatchexecuteInnerPayload_(articleId) {
  return '["garturlreq",' +
    '[[' +
      '["en-US","US",["FINANCE_TOP_INDICES","WEB_TEST_1_0_0"],null,null,1,1,"US:en",null,180,null,null,null,null,null,0,null,null,[1608992183,723341000]],' +
      '"en-US","US",1,[2,3,4,8],1,0,"655000234",0,0,null,0' +
    '],' +
    '"' + articleId + '"' +
  ']';
}

/**
 * POST to batchexecute with retry on 429 (exponential backoff: 2s, 4s, 8s).
 * Returns the HTTPResponse or null if all retries failed.
 */
function batchexecutePostWithRetry_(payloadStr) {
  var maxRetries = 3;
  var backoffMs = 2000;

  for (var attempt = 0; attempt <= maxRetries; attempt++) {
    if (attempt > 0) {
      Logger.log("batchexecutePostWithRetry_: retry " + attempt + " after " + backoffMs + "ms backoff");
      Utilities.sleep(backoffMs);
      backoffMs *= 2;
    }

    try {
      var post = UrlFetchApp.fetch(
        "https://news.google.com/_/DotsSplashUi/data/batchexecute?rpcids=Fbv4je", {
        method: "post",
        muteHttpExceptions: true,
        followRedirects: true,
        contentType: "application/x-www-form-urlencoded;charset=UTF-8",
        headers: {
          "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36",
          "Referer": "https://news.google.com/"
        },
        payload: payloadStr,
        timeout: 20000
      });

      var code = post.getResponseCode();
      if (code !== 429) return post;

      Logger.log("batchexecutePostWithRetry_: HTTP 429 on attempt " + (attempt + 1));
    } catch (e) {
      Logger.log("batchexecutePostWithRetry_: fetch error on attempt " + (attempt + 1) + ": " + (e && e.message ? e.message : e));
    }
  }

  Logger.log("batchexecutePostWithRetry_: all " + (maxRetries + 1) + " attempts failed with 429");
  return null;
}

/**
 * Batch-resolve multiple Google News article IDs in a single batchexecute POST.
 * Sends all IDs as separate Fbv4je envelopes in one request — avoids per-article 429s.
 *
 * @param {string[]} articleIds - Array of base64 article tokens
 * @returns {Object} Map of { articleId: resolvedUrl } (empty string if unresolved)
 */
function callBatchexecuteDirectBatch_(articleIds) {
  var result = {};
  if (!articleIds || !articleIds.length) return result;

  // Initialize all IDs with empty string
  for (var k = 0; k < articleIds.length; k++) {
    result[articleIds[k]] = "";
  }

  try {
    // Build one envelope per article ID
    var envelopes = [];
    for (var i = 0; i < articleIds.length; i++) {
      var inner = buildBatchexecuteInnerPayload_(articleIds[i]);
      envelopes.push(["Fbv4je", inner, null, "generic"]);
    }

    var fReq = JSON.stringify([envelopes]);
    var post = batchexecutePostWithRetry_("f.req=" + encodeURIComponent(fReq));
    if (!post) return result;

    var postCode = post.getResponseCode();
    Logger.log("callBatchexecuteDirectBatch_: HTTP " + postCode + " for " + articleIds.length + " article IDs");

    var body = String(post.getContentText() || "");
    if (!body) return result;

    // Parse multi-article response: find all garturlres markers + extract URLs
    var urls = parseBatchexecuteResponseMulti_(body);
    Logger.log("callBatchexecuteDirectBatch_: extracted " + urls.length + " URLs from response");

    // Map resolved URLs back to article IDs by position
    for (var j = 0; j < Math.min(urls.length, articleIds.length); j++) {
      if (urls[j] && isGoodResolvedPublisherUrl_(urls[j])) {
        result[articleIds[j]] = urls[j];
      }
    }

    return result;
  } catch (e) {
    Logger.log("callBatchexecuteDirectBatch_ error: " + (e && e.message ? e.message : e));
    return result;
  }
}

/**
 * Parse a batch response containing multiple garturlres results.
 * Returns an array of resolved URLs in order.
 */
function parseBatchexecuteResponseMulti_(body) {
  var urls = [];
  if (!body) return urls;

  // Strategy A: find all garturlres markers and extract URLs
  var re = /garturlres\\?",\\?"(https?:\/\/[^"\\]+)/g;
  var m;
  while ((m = re.exec(body)) !== null) {
    if (m[1] && isGoodResolvedPublisherUrl_(m[1])) {
      urls.push(m[1]);
    }
  }
  if (urls.length > 0) return urls;

  // Strategy B: split by double newline and parse each chunk
  var cleaned = body.replace(/^\)\]\}'\s*/, "");
  var parts = cleaned.split("\n\n");
  for (var p = 0; p < parts.length; p++) {
    var url = tryParseOneBatchPart_(parts[p]);
    if (url) urls.push(url);
  }
  if (urls.length > 0) return urls;

  // Strategy C: scan for all non-Google-News URLs
  var allUrls = body.match(/"(https?:\/\/(?!news\.google\.com)[^"]+)"/g) || [];
  for (var i = 0; i < allUrls.length; i++) {
    var candidate = allUrls[i].replace(/^"|"$/g, "");
    if (isGoodResolvedPublisherUrl_(candidate)) {
      urls.push(candidate);
    }
  }

  return urls;
}

/**
 * Call batchexecute with signature and timestamp extracted from the page.
 */
function callBatchexecuteWithSigTs_(articleId, timestamp, signature) {
  try {
    var innerPayload = '["garturlreq",' +
      '[[' +
        '["en-US","US",["FINANCE_TOP_INDICES","WEB_TEST_1_0_0"],null,null,1,1,"US:en",null,180,null,null,null,null,null,0,null,null,[1608992183,723341000]],' +
        '"en-US","US",1,[2,3,4,8],1,0,"' + timestamp + '",0,0,null,0' +
      '],' +
      '"' + articleId + '",' +
      '"' + timestamp + '",' +
      '"' + signature + '"' +
    ']';

    var fReq = JSON.stringify([
      [["Fbv4je", innerPayload, null, "generic"]]
    ]);

    var post = UrlFetchApp.fetch("https://news.google.com/_/DotsSplashUi/data/batchexecute", {
      method: "post",
      muteHttpExceptions: true,
      followRedirects: true,
      contentType: "application/x-www-form-urlencoded;charset=UTF-8",
      headers: {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
      },
      payload: "f.req=" + encodeURIComponent(fReq),
      timeout: 20000
    });

    return parseBatchexecuteResponse_(post);
  } catch (e) {
    Logger.log("callBatchexecuteWithSigTs_ error: " + (e && e.message ? e.message : e));
    return "";
  }
}

/**
 * Call batchexecute using the legacy data-p attribute payload.
 */
function callBatchexecuteWithDataP_(dataP) {
  try {
    var jsonStr = dataP.replace("%.@.", '["garturlreq",');
    var obj = JSON.parse(jsonStr);
    if (Array.isArray(obj)) obj = obj.slice(0, -6).concat(obj.slice(-2));

    var fReq = JSON.stringify([
      [["Fbv4je", JSON.stringify(obj), "null", "generic"]]
    ]);

    var post = UrlFetchApp.fetch("https://news.google.com/_/DotsSplashUi/data/batchexecute", {
      method: "post",
      muteHttpExceptions: true,
      followRedirects: true,
      contentType: "application/x-www-form-urlencoded;charset=UTF-8",
      headers: { "User-Agent": "Mozilla/5.0" },
      payload: { "f.req": fReq },
      timeout: 20000
    });

    return parseBatchexecuteResponse_(post);
  } catch (e) {
    return "";
  }
}

/**
 * Parse the batchexecute response to extract the publisher URL.
 * Google wraps the response with )]}' prefix and may use \n\n separators.
 */
function parseBatchexecuteResponse_(post) {
  var t = String(post.getContentText() || "");
  if (!t) {
    Logger.log("parseBatchexecuteResponse_: empty response body");
    return "";
  }

  // Response may have )]}' prefix
  var cleaned = t.replace(/^\)\]\}'\s*/, "");

  // Try splitting by double newline (modern format has multiple JSON chunks)
  var parts = cleaned.split("\n\n");
  for (var p = 0; p < parts.length; p++) {
    var url = tryParseOneBatchPart_(parts[p]);
    if (url) return url;
  }

  // Strategy B: search for garturlres marker (matches the proven gist approach)
  // The response may contain ["garturlres","https://publisher-url.com",...] with varying escaping
  var garIdx = t.indexOf("garturlres");
  if (garIdx >= 0) {
    var afterGar = t.substring(garIdx);
    // Match URL after garturlres with various quote/escape patterns
    var garMatch = afterGar.match(/garturlres\\?",\\?"(https?:\/\/[^"\\]+)/);
    if (garMatch && garMatch[1] && isGoodResolvedPublisherUrl_(garMatch[1])) {
      Logger.log("parseBatchexecuteResponse_: found URL via garturlres marker → " + garMatch[1]);
      return garMatch[1];
    }
  }

  // Strategy C: scan for any non-Google-News URL in the response
  var urlMatch = cleaned.match(/"(https?:\/\/(?!news\.google\.com)[^"]+)"/);
  if (urlMatch && urlMatch[1] && isGoodResolvedPublisherUrl_(urlMatch[1])) {
    Logger.log("parseBatchexecuteResponse_: found URL via regex fallback → " + urlMatch[1]);
    return urlMatch[1];
  }

  Logger.log("parseBatchexecuteResponse_: no URL found. HTTP " + post.getResponseCode() + ". Response (first 500): " + t.slice(0, 500));
  return "";
}

function tryParseOneBatchPart_(text) {
  try {
    var outer = JSON.parse(text);
    if (!Array.isArray(outer)) return "";

    // Walk nested arrays looking for the inner JSON string at [N][2]
    for (var i = 0; i < outer.length; i++) {
      if (!Array.isArray(outer[i])) continue;
      var innerStr = outer[i][2];
      if (typeof innerStr !== "string") continue;

      try {
        var inner = JSON.parse(innerStr);
        // URL is typically at inner[1]
        var url = inner && inner[1] ? String(inner[1]) : "";
        if (isGoodResolvedPublisherUrl_(url)) return url;
        // Also check inner[0] in case structure differs
        url = inner && inner[0] ? String(inner[0]) : "";
        if (isGoodResolvedPublisherUrl_(url)) return url;
      } catch (e2) {}
    }
  } catch (e) {}
  return "";
}

function extractGoogleNewsToken_(u) {
  let m = String(u).match(/\/rss\/articles\/([^?]+)/i);
  if (m && m[1]) return m[1];

  m = String(u).match(/\/articles\/([^?]+)/i);
  if (m && m[1]) return m[1];

  m = String(u).match(/\/read\/([^?]+)/i);
  if (m && m[1]) return m[1];

  return "";
}

/**
 * Simplified offline decoder for Google News article tokens.
 * Based on https://gist.github.com/huksley/bc3cb046157a99cd9d1517b32f91a99e
 *
 * Google News tokens encode the publisher URL in a simple binary format:
 *   [0x08, 0x13, 0x22] <varint length> <URL string> [0xD2, 0x01, 0x00]
 *
 * Returns { url: string, isNewStyle: boolean }.
 *   - url: the decoded publisher URL (empty string if decode fails)
 *   - isNewStyle: true if the token is a post-July-2024 "AU_yqL" token
 *     that cannot be decoded offline (requires batchexecute API)
 */
function decodeGoogleNewsTokenSimple_(token) {
  var result = { url: "", isNewStyle: false };
  if (!token) return result;

  try {
    var bytes = Utilities.base64DecodeWebSafe(token);
    // ISO-8859-1 preserves byte-to-char mapping (1 byte = 1 char)
    var str = Utilities.newBlob(bytes).getDataAsString("ISO-8859-1");

    // Strip known prefix bytes [0x08, 0x13, 0x22]
    var prefix = String.fromCharCode(0x08, 0x13, 0x22);
    if (str.substring(0, 3) === prefix) {
      str = str.substring(3);
    }

    // Strip known suffix bytes [0xD2, 0x01, 0x00]
    var suffix = String.fromCharCode(0xD2, 0x01, 0x00);
    if (str.length >= 3 && str.substring(str.length - 3) === suffix) {
      str = str.substring(0, str.length - 3);
    }

    // Read varint length byte(s)
    var firstByte = str.charCodeAt(0);
    var urlLen, urlStart;

    if (firstByte >= 0x80) {
      // Two-byte varint: (byte0 & 0x7F) | (byte1 << 7)
      var secondByte = str.charCodeAt(1);
      urlLen = (firstByte & 0x7F) | (secondByte << 7);
      urlStart = 2;
    } else {
      urlLen = firstByte;
      urlStart = 1;
    }

    if (urlLen <= 0 || urlStart + urlLen > str.length) return result;

    var extracted = str.substring(urlStart, urlStart + urlLen);

    // Detect new-style encoding (introduced July 2024)
    // These tokens start with "AU_yqL" and cannot be decoded offline.
    if (extracted.indexOf("AU_yqL") === 0) {
      result.isNewStyle = true;
      return result;
    }

    // Validate: must be a publisher URL
    if (/^https?:\/\//.test(extracted) && isGoodResolvedPublisherUrl_(extracted)) {
      result.url = extracted;
    }

    return result;
  } catch (e) {
    Logger.log("decodeGoogleNewsTokenSimple_ error: " + (e && e.message ? e.message : e));
    return result;
  }
}

function decodeGoogleNewsTokenToUrl_(token) {
  try {
    var bytes = Utilities.base64DecodeWebSafe(token);
    var bin = Utilities.newBlob(bytes).getDataAsString("ISO-8859-1");

    // Strategy 1: protobuf-aware extraction of length-delimited string fields
    var protoUrls = extractUrlsFromProtobuf_(bytes);
    var protoBest = pickBestPublisherUrl_(protoUrls);
    if (protoBest) return protoBest;

    // Strategy 2: brute-force regex scan (original approach)
    var urls = extractAllHttpUrlsFromBinary_(bin);
    var best = pickBestPublisherUrl_(urls);
    if (best) return best;

    Logger.log("decodeGoogleNewsTokenToUrl_: no URLs found in token (length=" + bytes.length + ")");
    return "";
  } catch (e) {
    Logger.log("decodeGoogleNewsTokenToUrl_ error: " + (e && e.message ? e.message : e));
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

/**
 * Parse protobuf wire-format bytes to extract length-delimited string fields
 * that look like URLs. Google News article tokens encode the publisher URL
 * as a protobuf string field (wire type 2 = length-delimited).
 */
function extractUrlsFromProtobuf_(bytes) {
  var urls = [];
  if (!bytes || !bytes.length) return urls;

  try {
    extractUrlsFromProtobufInner_(bytes, 0, bytes.length, urls, 0);
  } catch (e) {
    // Malformed protobuf — return whatever we found so far
  }
  return urls;
}

function extractUrlsFromProtobufInner_(bytes, start, end, urls, depth) {
  if (depth > 5) return; // prevent deep recursion on malformed data

  var i = start;
  while (i < end) {
    var tag = bytes[i] & 0xFF;
    var wireType = tag & 0x07;
    i++;
    if (i >= end) break;

    if (wireType === 0) {
      // Varint: skip bytes until MSB is 0
      while (i < end && (bytes[i] & 0x80) !== 0) i++;
      i++;
    } else if (wireType === 2) {
      // Length-delimited: read varint length, then extract content
      var fieldLen = 0;
      var shift = 0;
      while (i < end) {
        var b = bytes[i] & 0xFF;
        i++;
        fieldLen |= (b & 0x7F) << shift;
        shift += 7;
        if ((b & 0x80) === 0) break;
      }

      if (fieldLen > 0 && fieldLen <= 2000 && i + fieldLen <= end) {
        // Try to interpret the field as a UTF-8 string
        try {
          var fieldBytes = [];
          for (var j = i; j < i + fieldLen; j++) fieldBytes.push(bytes[j]);
          var fieldStr = Utilities.newBlob(fieldBytes).getDataAsString("UTF-8");
          if (/^https?:\/\//.test(fieldStr) && isGoodResolvedPublisherUrl_(fieldStr.trim())) {
            urls.push(fieldStr.trim());
          }
        } catch (e) {}
        // Also try recursing into nested messages
        try {
          extractUrlsFromProtobufInner_(bytes, i, i + fieldLen, urls, depth + 1);
        } catch (e) {}
      }
      i += Math.max(0, fieldLen);
    } else if (wireType === 5) {
      i += 4; // 32-bit fixed
    } else if (wireType === 1) {
      i += 8; // 64-bit fixed
    } else {
      break; // unknown wire type — stop parsing
    }
  }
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
    // Normalize /rss/articles/ → /articles/ to get HTML instead of RSS/XML
    var htmlUrl = normalizeGoogleNewsToHtmlUrl_(u);

    var res = UrlFetchApp.fetch(htmlUrl, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
      },
      timeout: 20000
    });

    var body = res.getContentText() || "";

    var m = body.match(/data-n-au="([^"]+)"/i);
    if (m && m[1]) {
      var candidate = decodeHtmlEntities_(m[1]);
      if (isGoodResolvedPublisherUrl_(candidate)) return candidate;
    }

    m = body.match(/https?:\/\/www\.google\.com\/url\?[^"']*url=([^&"']+)/i);
    if (m && m[1]) {
      var candidate2 = decodeURIComponent(m[1]);
      if (isGoodResolvedPublisherUrl_(candidate2)) return candidate2;
    }

    // Prefer URLs from <a href="..."> tags — these are actual links, not namespace URIs
    var aHrefs = body.match(/<a[^>]+href=["'](https?:\/\/[^"']+)["']/gi) || [];
    for (var i = 0; i < aHrefs.length; i++) {
      var hm = aHrefs[i].match(/href=["'](https?:\/\/[^"']+)["']/i);
      if (hm && hm[1] && isGoodResolvedPublisherUrl_(hm[1])) return hm[1];
    }

    // Last resort: scan all URLs, but skip xmlns/namespace patterns
    var all = body.match(/https?:\/\/[^"' <>\]]+/g) || [];
    var publisher = all.find(function (href) {
      return isGoodResolvedPublisherUrl_(href) && !isNamespaceOrSpecUrl_(href);
    });

    if (!publisher) {
      Logger.log("scrapePublisherFromWrapperHtml_: no publisher URL found in HTML from " + htmlUrl);
    }
    return publisher || "";
  } catch (e) {
    Logger.log("scrapePublisherFromWrapperHtml_ error: " + (e && e.message ? e.message : e));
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
  return decodeXmlEntities_(s);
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
 * Sheet-based article lookup (fallback when URL resolution fails)
 * ========================================================================= */

/**
 * Look up an article by URL in the Raw Articles sheet.
 * Returns {title, source, theme} if found, null otherwise.
 * Used as a fallback to show stored titles when Google News resolution fails.
 */
function rpt_lookupArticleByUrl_(url) {
  if (!url) return null;
  try {
    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(RAW_SHEET);
    if (!sh) return null;

    var lastRow = sh.getLastRow();
    if (lastRow < 2) return null;

    var needle = normalizeLink_(url);

    // Read columns A-D (Title, Link, Date, Source) and E (Theme)
    var lastCol = Math.min(sh.getLastColumn(), 7);
    var data = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();

    for (var i = 0; i < data.length; i++) {
      var rowLink = normalizeLink_(String(data[i][1] || ""));
      if (rowLink === needle) {
        return {
          title: String(data[i][0] || "").trim(),
          source: String(data[i][3] || "").trim(),
          theme: String(data[i][4] || "").trim()
        };
      }
    }
    return null;
  } catch (e) {
    Logger.log("rpt_lookupArticleByUrl_ error: " + (e && e.message ? e.message : e));
    return null;
  }
}

/* =========================================================================
 * 2) AI generation (robust JSON + safe rendering)
 * ========================================================================= */

function generateAiBits_(article, themeLabel) {
  const rawSource = rpt_buildArticleSourceText_(article);
  const sourceText = cleanForModel_(rawSource).slice(0, 9000);
  const theme = String(themeLabel || "").trim();

  if (!sourceText || sourceText.length < 80 || isBlockedArticleText_(sourceText)) {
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
    raw = aiGenerateJson_(prompt); // dependency elsewhere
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
    const raw = aiGenerateJson_(prompt);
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

function fallbackAi_(article) {
  const relevance20 = fallbackRelevance20_();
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
  const t = String(title || "").trim();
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
