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
  const ogTitle = matchMeta_(html, /<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["'][^>]*>/i);
  const titleTag = match_(html, /<title[^>]*>([^<]+)<\/title>/i);
  const title = cleanText_(ogTitle || titleTag || "Untitled");

  // Image candidates (best for report image)
  const imageCandidates = extractImageCandidates_(html);
  const ogImage = imageCandidates.length ? resolveUrl_(imageCandidates[0], url) : "";

  // Description (optional)
  const desc = matchMeta_(html, /<meta[^>]+name=["']description["'][^>]+content=["']([^"']+)["'][^>]*>/i)
            || matchMeta_(html, /<meta[^>]+property=["']og:description["'][^>]+content=["']([^"']+)["'][^>]*>/i);

  // Site name from og:site_name (e.g. "Fast Company", "BBC News")
  const siteName = cleanText_(
    matchMeta_(html, /<meta[^>]+property=["']og:site_name["'][^>]+content=["']([^"']+)["'][^>]*>/i) || ""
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
 *   direct → Jina Reader → scraping API (for blocked sites) → Wayback Machine.
 * Returns {html, source, httpCode}.
 * source is "direct", "jina", "scrapingapi", "wayback", or "none".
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

  // If direct fetch looks good, return it
  if (directCode < 400 && directHtml.length > 200 && !isBlockedArticleText_(directHtml)) {
    return { html: directHtml, source: "direct", httpCode: directCode };
  }

  // directOnly mode: caller has cached fallback data, skip expensive tiers
  if (o.directOnly) {
    Logger.log("fetchHtmlWithFallbacks_: directOnly mode, skipping scraping/wayback for " + url);
    return { html: directHtml || "", source: "none", httpCode: directCode };
  }

  // 2. Jina Reader — free article extraction with JS rendering (1,000 req/day)
  if (Date.now() - t0 > timeBudget) {
    Logger.log("fetchHtmlWithFallbacks_: time budget exhausted after direct fetch for " + url);
    return { html: directHtml || "", source: "none", httpCode: directCode };
  }
  onTier("jina");
  var jinaResult = fetchViaJinaReader_(url);
  if (jinaResult) {
    return jinaResult;
  }

  // 3. Scraping API — handles Akamai/Cloudflare-blocked sites with JS rendering
  if (Date.now() - t0 > timeBudget) {
    Logger.log("fetchHtmlWithFallbacks_: time budget exhausted after jina for " + url);
    return { html: directHtml || "", source: "none", httpCode: directCode };
  }
  onTier("scrapingapi");
  var scrapingResult = fetchViaScrapingApi_(url);
  if (scrapingResult) {
    return scrapingResult;
  }

  // Google Cache removed — service shut down Dec 2024

  // 4. Try Wayback Machine
  if (Date.now() - t0 > timeBudget) {
    Logger.log("fetchHtmlWithFallbacks_: time budget exhausted after scrapingapi for " + url);
    return { html: directHtml || "", source: "none", httpCode: directCode };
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
        if (wbHtml.length > 500 && !isBlockedArticleText_(wbHtml)) {
          return { html: wbHtml, source: "wayback", httpCode: wbResp.getResponseCode() };
        }
      }
    }
  } catch (e) {
    Logger.log("fetchHtmlWithFallbacks_: Wayback error: " + (e.message || e));
  }

  // 5. Nothing worked — return whatever we got from direct fetch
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

/**
 * Fetch article content via Jina Reader API.
 * Jina renders JS, bypasses common bot protection, and extracts clean article content.
 * Free tier: 1,000 requests/day (no API key required).
 * Optional: set JINA_API_KEY script property for higher rate limits.
 *
 * Returns {html, source, httpCode} or null if unavailable/failed.
 */
function fetchViaJinaReader_(url) {
  var jinaUrl = "https://r.jina.ai/" + url;

  var headers = {
    "Accept": "text/html",
    "X-Return-Format": "html"
  };

  // Optional API key for higher rate limits
  try {
    var apiKey = String(PropertiesService.getScriptProperties().getProperty("JINA_API_KEY") || "").trim();
    if (apiKey) {
      headers["Authorization"] = "Bearer " + apiKey;
    }
  } catch (e) { /* properties unavailable */ }

  try {
    var resp = UrlFetchApp.fetch(jinaUrl, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: headers
    });

    var code = resp.getResponseCode();
    var html = resp.getContentText();

    if (code >= 200 && code < 300 && html.length > 500 && !isBlockedArticleText_(html)) {
      Logger.log("fetchViaJinaReader_: success for " + url + " (" + html.length + " chars)");
      return { html: html, source: "jina", httpCode: code };
    }

    Logger.log("fetchViaJinaReader_: returned " + code + " (" + html.length + " chars) for " + url);
  } catch (e) {
    Logger.log("fetchViaJinaReader_: error for " + url + ": " + (e.message || e));
  }

  return null;
}

function extractImageCandidates_(html) {
  const candidates = [];
  const add = (value) => {
    const clean = cleanText_(value || "");
    if (!clean) return;
    if (clean.startsWith("data:")) return;
    candidates.push(clean);
  };

  add(matchMeta_(html, /<meta[^>]+property=["']og:image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(matchMeta_(html, /<meta[^>]+property=["']og:image:secure_url["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(matchMeta_(html, /<meta[^>]+name=["']twitter:image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(matchMeta_(html, /<meta[^>]+name=["']twitter:image:src["'][^>]+content=["']([^"']+)["'][^>]*>/i));
  add(matchMeta_(html, /<meta[^>]+itemprop=["']image["'][^>]+content=["']([^"']+)["'][^>]*>/i));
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
  // strip scripts/styles
  let t = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<!--[\s\S]*?-->/g, " ");

  // remove nav/footer/aside-ish blocks crudely
  t = t.replace(/<(nav|footer|aside)[\s\S]*?<\/\1>/gi, " ");

  // convert <br> and </p> into newlines
  t = t.replace(/<br\s*\/?>/gi, "\n").replace(/<\/p>/gi, "\n");

  // remove tags
  t = t.replace(/<[^>]+>/g, " ");

  // clean whitespace
  t = t.replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();

  // keep it bounded (Gemini + PDF)
  if (t.length > 12000) t = t.slice(0, 12000) + " ...";
  return t;
}

/** Extract first capture group from a regex match. */
function match_(s, re) {
  const m = s.match(re);
  return m ? m[1] : "";
}

// matchMeta_ was identical to match_; kept as alias for backward compat
var matchMeta_ = match_;

function cleanText_(s) {
  return (s || "").replace(/\s+/g, " ").trim();
}
