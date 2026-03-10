/******************************
 * ArticleFetch.gs
 ******************************/
function fetchArticleMeta_(url) {
  var result = fetchHtmlWithFallbacks_(url);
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
    text: bodyText
  };
}

/**
 * Fetch HTML with fallback chain: direct → Wayback Machine → Archive.org Save Page Now.
 * Returns {html, source, httpCode}.
 * source is "direct", "wayback", "archivesave", or "none".
 *
 * For JS-rendered sites (e.g. mckinsey.com) the direct fetch may return a large HTML
 * shell but with very little readable text. We detect this "thin content" scenario and
 * fall through to archive-based sources that may have a server-rendered snapshot.
 */
function fetchHtmlWithFallbacks_(url) {
  var fetchHeaders = {
    "User-Agent": BROWSER_USER_AGENT,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
    "Cache-Control": "no-cache"
  };

  // 1. Direct fetch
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

  // If direct fetch looks good AND has enough readable content, return it
  if (directCode < 400 && directHtml.length > 200
      && !isBlockedArticleText_(directHtml) && !isThinContent_(directHtml)) {
    return { html: directHtml, source: "direct", httpCode: directCode };
  }

  // Log why we're falling through
  if (directHtml.length > 200 && isThinContent_(directHtml)) {
    Logger.log("fetchHtmlWithFallbacks_: thin content detected (JS-rendered?) for " + url
      + " — trying archive sources");
  }

  // 2. Try Wayback Machine
  try {
    var wbCheckUrl = "https://archive.org/wayback/available?url=" + encodeURIComponent(url);
    var wbCheck = UrlFetchApp.fetch(wbCheckUrl, { muteHttpExceptions: true });
    if (wbCheck.getResponseCode() < 400) {
      var wbData = JSON.parse(wbCheck.getContentText());
      var snapshot = wbData && wbData.archived_snapshots && wbData.archived_snapshots.closest;
      if (snapshot && snapshot.available && snapshot.url) {
        var wbResp = UrlFetchApp.fetch(snapshot.url, {
          followRedirects: true,
          muteHttpExceptions: true,
          headers: { "User-Agent": BROWSER_USER_AGENT }
        });
        var wbHtml = wbResp.getContentText();
        if (wbHtml.length > 500 && !isBlockedArticleText_(wbHtml) && !isThinContent_(wbHtml)) {
          return { html: wbHtml, source: "wayback", httpCode: wbResp.getResponseCode() };
        }
      }
    }
  } catch (e) {
    Logger.log("fetchHtmlWithFallbacks_: Wayback error: " + (e.message || e));
  }

  // 3. Try Archive.org Save Page Now (triggers a fresh crawl — their crawler renders JS)
  try {
    var archiveUrl = tryArchiveOrgSave_(url);
    if (archiveUrl) {
      var archResp = UrlFetchApp.fetch(archiveUrl, {
        followRedirects: true,
        muteHttpExceptions: true,
        headers: { "User-Agent": BROWSER_USER_AGENT }
      });
      var archHtml = archResp.getContentText();
      if (archHtml.length > 500 && !isBlockedArticleText_(archHtml)) {
        return { html: archHtml, source: "archivesave", httpCode: archResp.getResponseCode() };
      }
    }
  } catch (e) {
    Logger.log("fetchHtmlWithFallbacks_: Archive.org Save error: " + (e.message || e));
  }

  // 4. Nothing worked — return whatever we got from direct fetch
  return { html: directHtml || "", source: "none", httpCode: directCode };
}

/**
 * Detect "thin content" — pages where the HTML is large but readable text is minimal.
 * Common with JS-rendered sites (React/Next.js) like mckinsey.com, where UrlFetchApp
 * gets the shell HTML but not the client-rendered article body.
 *
 * Returns true if the page looks like a JS shell with little readable content.
 */
function isThinContent_(html) {
  if (!html || html.length < 500) return false;

  // Quick readable-text extraction (lighter than extractReadableText_)
  var text = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<!--[\s\S]*?-->/g, " ")
    .replace(/<(nav|footer|aside|header)[\s\S]*?<\/\1>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  // If total HTML is sizable but readable text is tiny, it's a JS shell
  // Threshold: less than 300 chars of readable text from 2KB+ of HTML
  if (html.length > 2000 && text.length < 300) return true;

  // Ratio check: if readable text is <5% of HTML size, likely a JS app shell
  if (html.length > 5000 && (text.length / html.length) < 0.05) return true;

  return false;
}

/**
 * Trigger Archive.org's Save Page Now to get a fresh server-rendered snapshot.
 * Returns the archived page URL or null if it fails.
 * Shared helper used by both articlefetch and pdf fallback chains.
 */
function tryArchiveOrgSave_(url) {
  try {
    var saveUrl = "https://web.archive.org/save/" + url;
    var resp = UrlFetchApp.fetch(saveUrl, {
      method: "get",
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        "User-Agent": BROWSER_USER_AGENT,
        "Accept": "text/html,*/*"
      }
    });
    var code = resp.getResponseCode();
    if (code >= 200 && code < 400) {
      var finalUrl = (resp.getFinalUrl && resp.getFinalUrl()) ? resp.getFinalUrl() : null;
      if (finalUrl && finalUrl.indexOf("web.archive.org") >= 0) {
        return finalUrl;
      }
      var headers = resp.getHeaders();
      var contentLocation = headers["Content-Location"] || headers["content-location"];
      if (contentLocation) {
        return "https://web.archive.org" + contentLocation;
      }
      var linkHeader = headers["Link"] || headers["link"];
      if (linkHeader) {
        var archiveMatch = linkHeader.match(/<(https?:\/\/web\.archive\.org\/web\/[^>]+)>/);
        if (archiveMatch) return archiveMatch[1];
      }
    }
    return null;
  } catch (e) {
    Logger.log("tryArchiveOrgSave_: error for " + url + ": " + (e.message || e));
    return null;
  }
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
