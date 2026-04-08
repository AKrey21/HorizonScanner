/******************************
 * ArticleFetch.gs
 ******************************/
function fetchArticleMeta_(url, opts) {
  var result = fetchHtmlWithFallbacks_(url, opts);
  var html = result.html;

  if (result.source !== "direct") {
    Logger.log("fetchArticleMeta_: used " + result.source + " for " + url);
  }

  if (!html || html.length < 200) {
    return { url: url, title: "Untitled", description: "", ogImage: "", siteName: "", text: "" };
  }

  // Title: prefer og:title, then <title>
  const ogTitle = match_(html, /<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["'][^>]*>/i);
  const titleTag = match_(html, /<title[^>]*>([^<]+)<\/title>/i);
  const title = cleanText_(ogTitle || titleTag || "Untitled");

  // Image candidates (best for report image)
  const imageCandidates = extractImageCandidates_(html);
  const ogImage = imageCandidates.length ? resolveUrl_(imageCandidates[0], url) : "";

  // Description (optional)
  const desc = match_(html, /<meta[^>]+name=["']description["'][^>]+content=["']([^"']+)["'][^>]*>/i)
            || match_(html, /<meta[^>]+property=["']og:description["'][^>]+content=["']([^"']+)["'][^>]*>/i);

  // Site name from og:site_name (e.g. "Fast Company", "BBC News")
  const siteName = cleanText_(
    match_(html, /<meta[^>]+property=["']og:site_name["'][^>]+content=["']([^"']+)["'][^>]*>/i) || ""
  );

  // Main text extraction: lightweight heuristic
  // (If you already have weekly picks description/content, you can replace this with that.)
  const bodyText = extractReadableText_(html);

  return {
    url,
    title,
    description: cleanText_(desc || ""),
    ogImage: ogImage || "",
    siteName: siteName,
    text: bodyText,
    fetchSource: result.source
  };
}

/**
 * Fetch HTML with fallback chain:
 *   direct → amphtml → scraping API (for blocked/teaser pages) → Wayback Machine.
 * Returns {html, source, httpCode}.
 * source is "direct", "amphtml", "scrapingapi", "wayback", or "none".
 *
 * NOTE: UrlFetchApp.fetch() does NOT support a configurable timeout —
 * GAS enforces a hard ~60s per-request limit. We use timeBudgetMs to
 * cap the cumulative wall-clock time across all tiers instead.
 *
 * opts.timeBudgetMs — max total ms across all tiers (default 90000)
 * opts.onTier       — callback(tierName) called before each fallback tier attempt
 */
function fetchHtmlWithFallbacks_(url, opts) {
  var o = opts || {};
  var timeBudget = (typeof o.timeBudgetMs === "number" && o.timeBudgetMs > 0) ? o.timeBudgetMs : 90000;
  var onTier = typeof o.onTier === "function" ? o.onTier : function() {};
  var t0 = Date.now();

  var fetchHeaders = {
    "User-Agent": BROWSER_USER_AGENT,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
    "Cache-Control": "no-cache"
  };

  // 1. Direct fetch
  onTier("direct");
  var directCode = 0;
  var directHtml = "";
  try {
    var resp = UrlFetchApp.fetch(url, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: fetchHeaders
    });
    directCode = resp.getResponseCode();
    directHtml = resp.getContentText();
  } catch (e) {
    Logger.log("fetchHtmlWithFallbacks_: direct fetch error for " + url + ": " + (e.message || e));
  }

  var bestResult = fetch_pickBetterHtmlResult_(null, {
    html: directHtml || "",
    source: directHtml ? "direct" : "none",
    httpCode: directCode
  });
  var directQuality = bestResult && bestResult.quality ? bestResult.quality : fetch_evaluateHtmlCandidate_(directHtml);

  // If direct fetch looks complete, return it.
  if (directCode < 400 && directHtml.length > 200 && !directQuality.blocked && !directQuality.truncated) {
    return { html: directHtml, source: "direct", httpCode: directCode };
  }

  // directOnly mode: caller has cached fallback data, skip expensive tiers
  if (o.directOnly) {
    Logger.log("fetchHtmlWithFallbacks_: directOnly mode, skipping scraping/wayback for " + url);
    return { html: directHtml || "", source: "none", httpCode: directCode };
  }

  // 1b. AMP HTML — some publishers expose the full article there even when the
  // canonical page only contains a teaser or collapsed preview.
  var ampUrl = fetch_findAmpHtmlUrl_(directHtml, url);
  if (ampUrl && ampUrl !== url && Date.now() - t0 <= timeBudget) {
    onTier("amphtml");
    try {
      var ampResp = UrlFetchApp.fetch(ampUrl, {
        followRedirects: true,
        muteHttpExceptions: true,
        headers: fetchHeaders
      });
      var ampCode = ampResp.getResponseCode();
      var ampHtml = ampResp.getContentText();
      var ampResult = { html: ampHtml || "", source: "amphtml", httpCode: ampCode };
      bestResult = fetch_pickBetterHtmlResult_(bestResult, ampResult);

      var ampQuality = ampResult.quality || fetch_evaluateHtmlCandidate_(ampHtml);
      if (ampCode < 400 && ampHtml.length > 200 && !ampQuality.blocked && !ampQuality.truncated) {
        return { html: ampHtml, source: "amphtml", httpCode: ampCode };
      }
    } catch (e) {
      Logger.log("fetchHtmlWithFallbacks_: amphtml fetch error for " + ampUrl + ": " + (e.message || e));
    }
  }

  // 2. Scraping API — handles Akamai/Cloudflare-blocked sites with JS rendering
  if (Date.now() - t0 > timeBudget) {
    Logger.log("fetchHtmlWithFallbacks_: time budget exhausted after direct fetch for " + url);
    return bestResult ? { html: bestResult.html || "", source: bestResult.source || "none", httpCode: bestResult.httpCode || directCode } : { html: directHtml || "", source: "none", httpCode: directCode };
  }
  onTier("scrapingapi");
  var scrapingResult = fetchViaScrapingApi_(url);
  if (scrapingResult) {
    bestResult = fetch_pickBetterHtmlResult_(bestResult, scrapingResult);
    if (scrapingResult.httpCode < 400 && scrapingResult.html.length > 200) {
      var scrapingQuality = scrapingResult.quality || fetch_evaluateHtmlCandidate_(scrapingResult.html);
      if (!scrapingQuality.blocked && !scrapingQuality.truncated) {
        return { html: scrapingResult.html, source: "scrapingapi", httpCode: scrapingResult.httpCode };
      }
    }
  }

  // Google Cache removed — service shut down Dec 2024

  // 3. Try Wayback Machine
  if (Date.now() - t0 > timeBudget) {
    Logger.log("fetchHtmlWithFallbacks_: time budget exhausted after scrapingapi for " + url);
    return bestResult ? { html: bestResult.html || "", source: bestResult.source || "none", httpCode: bestResult.httpCode || directCode } : { html: directHtml || "", source: "none", httpCode: directCode };
  }
  onTier("wayback");
  try {
    var wbCheckUrl = "https://archive.org/wayback/available?url=" + encodeURIComponent(url);
    var wbCheck = UrlFetchApp.fetch(wbCheckUrl, { muteHttpExceptions: true });
    if (wbCheck.getResponseCode() < 400) {
      var wbData = JSON.parse(wbCheck.getContentText());
      var snapshot = wbData && wbData.archived_snapshots && wbData.archived_snapshots.closest;
      if (snapshot && snapshot.available && snapshot.url) {
        if (Date.now() - t0 > timeBudget) {
          Logger.log("fetchHtmlWithFallbacks_: time budget exhausted before wayback snapshot fetch for " + url);
          return { html: directHtml || "", source: "none", httpCode: directCode };
        }
        var wbResp = UrlFetchApp.fetch(snapshot.url, {
          followRedirects: true,
          muteHttpExceptions: true,
          headers: { "User-Agent": BROWSER_USER_AGENT }
        });
        var wbHtml = wbResp.getContentText();
        var wbResult = { html: wbHtml || "", source: "wayback", httpCode: wbResp.getResponseCode() };
        bestResult = fetch_pickBetterHtmlResult_(bestResult, wbResult);
        var wbQuality = wbResult.quality || fetch_evaluateHtmlCandidate_(wbHtml);
        if (wbHtml.length > 500 && !wbQuality.blocked && !wbQuality.truncated) {
          return { html: wbHtml, source: "wayback", httpCode: wbResp.getResponseCode() };
        }
      }
    }
  } catch (e) {
    Logger.log("fetchHtmlWithFallbacks_: Wayback error: " + (e.message || e));
  }

  // 4. Nothing worked — return whatever we got from direct fetch
  if (bestResult) {
    return {
      html: bestResult.html || "",
      source: bestResult.source || "none",
      httpCode: bestResult.httpCode || directCode
    };
  }
  return { html: directHtml || "", source: "none", httpCode: directCode };
}

/**
 * Fetch rendered HTML via a scraping API service.
 * Handles Akamai, Cloudflare, and JS-rendered sites by using a headless
 * browser with proxy rotation on the API side.
 *
 * Default provider: ScraperAPI (dedicated Akamai bypass, 1 credit per
 * JS-rendered request, 1,000 free credits/month, no credit card).
 * Also supports ScrapingAnt and ScrapingBee.
 *
 * Requires SCRAPE_KEY script property to be set.
 * Optional SCRAPING_API_PROVIDER property (default: "scraperapi").
 *
 * Returns {html, source, httpCode} or null if unavailable/failed.
 */
function fetchViaScrapingApi_(url) {
  var apiKey = "";
  try {
    apiKey = String(PropertiesService.getScriptProperties().getProperty("SCRAPE_KEY") || "").trim();
  } catch (e) { /* properties unavailable */ }

  if (!apiKey) return null;

  var provider = "";
  try {
    provider = String(PropertiesService.getScriptProperties().getProperty("SCRAPING_API_PROVIDER") || "").trim().toLowerCase();
  } catch (e) { /* default */ }
  if (!provider) provider = "scraperapi";

  try {
    var apiUrl = "";
    // NOTE: GAS UrlFetchApp does not support configurable timeouts (~60s hard limit)
    var options = {
      muteHttpExceptions: true,
      followRedirects: true
    };

    if (provider === "scraperapi") {
      // ScraperAPI: dedicated Akamai bypass, JS render = 1 credit, 5 concurrent on free plan
      apiUrl = "https://api.scraperapi.com/"
        + "?api_key=" + apiKey
        + "&url=" + encodeURIComponent(url)
        + "&render=true";
    } else if (provider === "scrapingant") {
      // ScrapingAnt: 10K credits/month free, JS render = 10 credits each
      apiUrl = "https://api.scrapingant.com/v2/general"
        + "?url=" + encodeURIComponent(url)
        + "&x-api-key=" + apiKey
        + "&browser=true";
    } else if (provider === "scrapingbee") {
      apiUrl = "https://app.scrapingbee.com/api/v1/"
        + "?api_key=" + apiKey
        + "&url=" + encodeURIComponent(url)
        + "&render_js=true";
    } else {
      Logger.log("fetchViaScrapingApi_: unknown provider '" + provider + "'");
      return null;
    }

    var resp = UrlFetchApp.fetch(apiUrl, options);
    var code = resp.getResponseCode();
    var html = resp.getContentText();

    if (code >= 200 && code < 300 && html.length > 500 && !isBlockedArticleText_(html)) {
      Logger.log("fetchViaScrapingApi_: success via " + provider + " for " + url
        + " (" + html.length + " chars)");
      return { html: html, source: "scrapingapi", httpCode: code };
    }

    Logger.log("fetchViaScrapingApi_: " + provider + " returned " + code
      + " (" + html.length + " chars) for " + url);
  } catch (e) {
    Logger.log("fetchViaScrapingApi_: error for " + url + ": " + (e.message || e));
  }

  return null;
}

function fetch_findAmpHtmlUrl_(html, baseUrl) {
  var raw = String(html || "");
  if (!raw) return "";

  var linkMatch = raw.match(/<link\b[^>]*rel=["']amphtml["'][^>]*href=["']([^"']+)["'][^>]*>/i) ||
    raw.match(/<link\b[^>]*href=["']([^"']+)["'][^>]*rel=["']amphtml["'][^>]*>/i);
  if (!linkMatch || !linkMatch[1]) return "";

  try {
    return new URL(linkMatch[1], baseUrl).toString();
  } catch (e) {
    return "";
  }
}

function fetch_evaluateHtmlCandidate_(html) {
  var raw = String(html || "");
  if (!raw) {
    return { blocked: false, truncated: false, textLength: 0, qualityScore: 0 };
  }

  var extracted = "";
  try {
    extracted = extractReadableText_(raw);
  } catch (e) {
    extracted = articlePlainText_(raw);
  }

  var plain = articlePlainText_(extracted || raw);
  var blocked = isBlockedArticleText_(raw) || isBlockedArticleText_(plain);
  var truncated = isLikelyTruncatedArticleText_(plain);
  var textLength = plain.length;
  var qualityScore = Math.min(textLength, 20000);
  if (truncated) qualityScore -= 9000;
  if (blocked) qualityScore -= 25000;

  return {
    blocked: blocked,
    truncated: truncated,
    textLength: textLength,
    qualityScore: qualityScore
  };
}

function fetch_pickBetterHtmlResult_(current, candidate) {
  if (!candidate || !candidate.html) return current;
  candidate.quality = fetch_evaluateHtmlCandidate_(candidate.html);
  if (!current) return candidate;

  var currentQuality = current.quality || fetch_evaluateHtmlCandidate_(current.html);
  if (candidate.quality.qualityScore !== currentQuality.qualityScore) {
    return candidate.quality.qualityScore > currentQuality.qualityScore ? candidate : current;
  }
  if (candidate.quality.textLength !== currentQuality.textLength) {
    return candidate.quality.textLength > currentQuality.textLength ? candidate : current;
  }
  return candidate.html.length > String(current.html || "").length ? candidate : current;
}

function extractImageCandidates_(html) {
  const candidates = [];
  const add = (value) => {
    const clean = cleanText_(value || "");
    if (!clean) return;
    if (clean.startsWith("data:")) return;
    candidates.push(clean);
  };

  add(match_(html, /<meta[^>]+property=["']og:image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(match_(html, /<meta[^>]+property=["']og:image:secure_url["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(match_(html, /<meta[^>]+name=["']twitter:image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(match_(html, /<meta[^>]+name=["']twitter:image:src["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(match_(html, /<meta[^>]+itemprop=["']image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(match_(html, /<link[^>]+rel=["']image_src["'][^>]+href=["']([^"']+)["'][^>]*>/i));

  return candidates;
}

function resolveUrl_(value, baseUrl) {
  const raw = cleanText_(value || "");
  if (!raw) return "";
  try {
    return new URL(raw, baseUrl).toString();
  } catch (e) {
    return raw;
  }
}

function extractReadableText_(html) {
  if (typeof pdf_extractArticleHtml_ === "function") {
    try {
      var articleHtml = pdf_extractArticleHtml_(html);
      var articleText = articlePlainText_(articleHtml);
      if (articleText && !isBlockedArticleText_(articleText)) {
        if (articleText.length > 12000) articleText = articleText.slice(0, 12000) + " ...";
        return articleText;
      }
    } catch (e) {
      Logger.log("extractReadableText_: pdf_extractArticleHtml_ failed: " + (e.message || e));
    }
  }

  let t = articlePlainText_(html);

  // keep it bounded (Gemini + PDF)
  if (t.length > 12000) t = t.slice(0, 12000) + " ...";
  return t;
}

/** Extract first capture group from a regex match. */
function match_(s, re) {
  const m = s.match(re);
  return m ? m[1] : "";
}

function cleanText_(s) {
  return (s || "").replace(/\s+/g, " ").trim();
}
