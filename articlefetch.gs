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

  // If HTML text is adequate, not thin
  if (text.length >= 300) return false;

  // HTML text is sparse — but check for embedded data (JSON-LD, __NEXT_DATA__) before
  // declaring thin content. extractEmbeddedArticleText_ can extract text from these
  // sources, so there's no need to trigger slow archive fallbacks.
  if (typeof extractEmbeddedArticleText_ === "function") {
    var embedded = extractEmbeddedArticleText_(html);
    if (embedded && embedded.length > 300) return false;
  }

  // Truly thin — no readable HTML text and no embedded data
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

  // If HTML-stripped text is thin, try embedded data sources (JSON-LD, __NEXT_DATA__)
  // These are common in JS-rendered sites like McKinsey (Next.js) that serve app shells
  if (t.length < 500) {
    var embedded = extractEmbeddedArticleText_(html);
    if (embedded && embedded.length > t.length) {
      t = embedded;
    }
  }

  // keep it bounded (Gemini + PDF)
  if (t.length > 12000) t = t.slice(0, 12000) + " ...";
  return t;
}

/**
 * Extract article text from embedded structured data in the HTML.
 * Works on JS-rendered sites (Next.js, React, etc.) where the article content
 * is embedded in JSON rather than rendered as visible HTML.
 *
 * Sources checked (in priority order):
 *   1. JSON-LD (schema.org) — articleBody, description fields
 *   2. __NEXT_DATA__ — Next.js page props containing article text
 */
function extractEmbeddedArticleText_(html) {
  if (!html) return "";

  // 1. Try JSON-LD structured data
  var jsonLdText = extractJsonLdArticleText_(html);
  if (jsonLdText && jsonLdText.length > 200) return jsonLdText;

  // 2. Try Next.js __NEXT_DATA__
  var nextText = extractNextDataText_(html);
  if (nextText && nextText.length > 200) return nextText;

  // Return whichever gave more content (even if short)
  return (jsonLdText && jsonLdText.length > (nextText || "").length) ? jsonLdText : (nextText || "");
}

/**
 * Extract article text from JSON-LD <script type="application/ld+json"> blocks.
 * Looks for schema.org Article types with articleBody or description fields.
 */
function extractJsonLdArticleText_(html) {
  var blocks = html.match(/<script[^>]+type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi);
  if (!blocks) return "";

  var best = "";
  for (var i = 0; i < blocks.length; i++) {
    var inner = blocks[i].replace(/<script[^>]*>/i, "").replace(/<\/script>/i, "").trim();
    try {
      var data = JSON.parse(inner);
      // Handle @graph arrays (common in WordPress, some CMS)
      var items = Array.isArray(data) ? data : (data["@graph"] ? data["@graph"] : [data]);
      for (var j = 0; j < items.length; j++) {
        var item = items[j];
        if (!item || typeof item !== "object") continue;
        var type = String(item["@type"] || "").toLowerCase();
        // Match article-like types
        if (type.indexOf("article") >= 0 || type.indexOf("report") >= 0
            || type.indexOf("blogposting") >= 0 || type.indexOf("newsarticle") >= 0
            || type.indexOf("webpage") >= 0) {
          var body = item.articleBody || item.text || "";
          if (typeof body === "string" && body.length > best.length) {
            best = body;
          }
          // Fall back to description if no body
          if (!best && item.description) {
            best = String(item.description);
          }
        }
      }
    } catch (e) { /* malformed JSON-LD, skip */ }
  }
  // Strip any HTML tags that might be in the JSON-LD text
  return cleanText_(best.replace(/<[^>]+>/g, " "));
}

/**
 * Extract article text from Next.js __NEXT_DATA__ embedded JSON.
 * Next.js apps (like mckinsey.com) embed page data in:
 *   <script id="__NEXT_DATA__" type="application/json">{ ... }</script>
 *
 * The article content is usually nested in pageProps under keys like
 * body, content, articleBody, text, description, or similar.
 */
function extractNextDataText_(html) {
  // Strategy 1: Classic __NEXT_DATA__ (Next.js 12 and Pages Router)
  var m = html.match(/<script[^>]+id=["']__NEXT_DATA__["'][^>]*>([\s\S]*?)<\/script>/i);
  if (m) {
    try {
      var data = JSON.parse(m[1]);
      var props = data && data.props && data.props.pageProps;
      if (props) {
        var text = findDeepestText_(props, 0);
        if (text && text.length > 200) return text;
      }
    } catch (e) { /* fall through to RSC strategy */ }
  }

  // Strategy 2: Next.js 13+ App Router with React Server Components
  // Uses self.__next_f.push([1,"..."]) calls containing serialized RSC payloads
  return extractNextRscText_(html);
}

/**
 * Extract article text from Next.js 13+ RSC (React Server Components) payloads.
 * App Router sites embed data via: self.__next_f.push([1,"...encoded JSON..."])
 * The payloads contain serialized component data with article text scattered across
 * multiple push() calls. We extract all string payloads and search for article content.
 */
function extractNextRscText_(html) {
  var pushes = html.match(/self\.__next_f\.push\(\s*\[\s*\d+\s*,\s*"((?:[^"\\]|\\.)*)"\s*\]\s*\)/g);
  if (!pushes || pushes.length === 0) return "";

  var best = "";
  for (var i = 0; i < pushes.length; i++) {
    // Extract the string payload from push([1,"..."])
    var payloadMatch = pushes[i].match(/push\(\s*\[\s*\d+\s*,\s*"((?:[^"\\]|\\.)*)"\s*\]\s*\)/);
    if (!payloadMatch) continue;

    var raw = payloadMatch[1];
    // Unescape the JS string (\\n → \n, \\" → ", \\/ → /, etc.)
    try {
      raw = JSON.parse('"' + raw + '"');
    } catch (e) { continue; }

    if (raw.length < 100) continue;

    // RSC payloads contain mixed format — look for JSON objects within them
    var jsonBlocks = raw.match(/\{[^{}]{200,}\}/g);
    if (jsonBlocks) {
      for (var j = 0; j < jsonBlocks.length; j++) {
        try {
          var obj = JSON.parse(jsonBlocks[j]);
          var found = findDeepestText_(obj, 0);
          if (found.length > best.length) best = found;
        } catch (e) { /* not valid JSON, skip */ }
      }
    }

    // Also check for long plain text segments (article paragraphs often appear as
    // raw strings between RSC control characters)
    var textSegments = raw.split(/[\x00-\x1f\[\]{}]/);
    for (var s = 0; s < textSegments.length; s++) {
      var seg = textSegments[s].trim();
      // Look for paragraph-length text (likely article content)
      if (seg.length > 200 && seg.length > best.length && !seg.match(/^[<\/{}":\[\]]/)) {
        // Strip any remaining HTML tags
        var cleaned = cleanText_(seg.replace(/<[^>]+>/g, " "));
        if (cleaned.length > best.length) best = cleaned;
      }
    }
  }
  return best;
}

/**
 * Recursively find the longest text string in a nested object.
 * Used to extract article body from __NEXT_DATA__ page props
 * where the nesting structure varies by site.
 * Prioritizes keys that look like article content fields.
 */
function findDeepestText_(obj, depth) {
  if (depth > 8) return ""; // prevent infinite recursion
  if (!obj || typeof obj !== "object") return "";

  // Priority keys likely to contain article text
  var priorityKeys = ["articleBody", "body", "content", "text", "rawContent",
    "bodyContent", "articleContent", "mainContent", "description", "summary",
    "htmlBody", "markdownBody", "bodyHtml", "contentHtml"];

  var best = "";

  // First pass: check priority keys for direct string values
  for (var i = 0; i < priorityKeys.length; i++) {
    var val = obj[priorityKeys[i]];
    if (typeof val === "string" && val.length > best.length) {
      best = val;
    }
  }
  // If we found a substantial text in a priority key, use it
  if (best.length > 500) {
    return cleanText_(best.replace(/<[^>]+>/g, " "));
  }

  // Second pass: recurse into nested objects/arrays
  var keys = Object.keys(obj);
  for (var k = 0; k < keys.length; k++) {
    var child = obj[keys[k]];
    if (typeof child === "string") {
      if (child.length > best.length && child.length > 200) {
        best = child;
      }
    } else if (Array.isArray(child)) {
      // For arrays, check if it's an array of text blocks (common in CMS)
      var joined = "";
      for (var a = 0; a < child.length && a < 50; a++) {
        if (typeof child[a] === "string") {
          joined += child[a] + " ";
        } else if (child[a] && typeof child[a] === "object") {
          var sub = findDeepestText_(child[a], depth + 1);
          if (sub.length > best.length) best = sub;
        }
      }
      if (joined.length > best.length) best = joined;
    } else if (child && typeof child === "object") {
      var sub = findDeepestText_(child, depth + 1);
      if (sub.length > best.length) best = sub;
    }
  }

  return cleanText_(best.replace(/<[^>]+>/g, " "));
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

/**
 * Debug helper — run from GAS editor to test the full fetch+extract pipeline
 * for any URL. Logs each extraction strategy's output length so you can see
 * what's working. Usage: paste a URL and run via Apps Script Run button.
 *
 * Example:
 *   debugFetchUrl_("https://www.mckinsey.com/capabilities/...")
 */
function debugFetchUrl_(url) {
  url = url || "https://www.mckinsey.com/capabilities/mckinsey-technology/our-insights/women-in-tech-and-ai-in-europe-can-the-region-close-its-gender-gap";

  Logger.log("=== debugFetchUrl_ ===");
  Logger.log("URL: " + url);

  // Step 1: Raw direct fetch (no fallbacks)
  var directHtml = "";
  var directCode = 0;
  try {
    var resp = UrlFetchApp.fetch(url, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        "User-Agent": BROWSER_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
      }
    });
    directCode = resp.getResponseCode();
    directHtml = resp.getContentText();
  } catch (e) {
    Logger.log("Direct fetch error: " + e.message);
  }

  Logger.log("\n--- Direct Fetch ---");
  Logger.log("HTTP status: " + directCode);
  Logger.log("HTML length: " + directHtml.length);
  Logger.log("Blocked? " + isBlockedArticleText_(directHtml));
  Logger.log("Thin content? " + (directHtml.length > 200 ? isThinContent_(directHtml) : "n/a (too short)"));

  if (directHtml.length > 0) {
    // Test each extraction strategy against direct HTML
    var ogTitle = matchMeta_(directHtml, /<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["'][^>]*>/i);
    var ogDesc = matchMeta_(directHtml, /<meta[^>]+property=["']og:description["'][^>]+content=["']([^"']+)["'][^>]*>/i);
    Logger.log("og:title: " + (ogTitle || "(none)"));
    Logger.log("og:description: " + (ogDesc ? ogDesc.substring(0, 150) : "(none)"));

    var jsonLd = extractJsonLdArticleText_(directHtml);
    Logger.log("JSON-LD text: " + jsonLd.length + " chars" + (jsonLd ? " — " + jsonLd.substring(0, 100) : ""));

    var nextData = extractNextDataText_(directHtml);
    Logger.log("Next.js text: " + nextData.length + " chars" + (nextData ? " — " + nextData.substring(0, 100) : ""));

    Logger.log("Has __NEXT_DATA__: " + !!directHtml.match(/__NEXT_DATA__/));
    Logger.log("RSC push() count: " + (directHtml.match(/self\.__next_f\.push/g) || []).length);

    var readable = extractReadableText_(directHtml);
    Logger.log("Readable text: " + readable.length + " chars" + (readable ? " — " + readable.substring(0, 100) : ""));
  }

  // Step 2: Full pipeline with fallbacks
  Logger.log("\n--- Full Pipeline (with fallbacks) ---");
  var result = fetchHtmlWithFallbacks_(url);
  Logger.log("Source used: " + result.source);
  Logger.log("HTTP code: " + result.httpCode);
  Logger.log("HTML length: " + (result.html ? result.html.length : 0));

  if (result.html && result.html.length > 200) {
    var nextData2 = extractNextDataText_(result.html);
    Logger.log("Next.js text from " + result.source + ": " + nextData2.length + " chars");

    var jsonLd2 = extractJsonLdArticleText_(result.html);
    Logger.log("JSON-LD text from " + result.source + ": " + jsonLd2.length + " chars");

    var readable2 = extractReadableText_(result.html);
    Logger.log("Readable text from " + result.source + ": " + readable2.length + " chars");
  }

  // Step 3: Final fetchArticleMeta_ result
  Logger.log("\n--- fetchArticleMeta_ Result ---");
  var meta = fetchArticleMeta_(url);
  Logger.log("Title: " + meta.title);
  Logger.log("Description: " + (meta.description ? meta.description.substring(0, 150) : "(none)"));
  Logger.log("Text length: " + (meta.text ? meta.text.length : 0));
  Logger.log("Text preview: " + (meta.text ? meta.text.substring(0, 200) : "(none)"));
  Logger.log("Image: " + (meta.ogImage || "(none)"));

  Logger.log("\n=== Done ===");
  return meta;
}
