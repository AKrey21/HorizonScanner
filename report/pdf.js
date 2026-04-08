/*********************************
 * pdf.gs — Article → Offline PDF
 *
 * Fetching:
 * - Uses fetchHtmlWithFallbacks_() (direct → scraping API → Wayback Machine)
 * - Archive.org Save Page Now as last-resort for blocked pages
 *
 * Rendering fallback ladder:
 * 1) Plain reader — deterministic article extraction + clean template
 * 2) AI reader — LLM cleanup only if deterministic extraction is weak
 * 3) Replica (article scope) — site CSS + article body with inlined assets
 * 4) Replica (full-lite) — reduced inlining for large pages
 *
 * Article extraction:
 * - Text-density scoring (Readability-style) as primary method
 * - Legacy regex-based extraction as fallback
 *
 * CSS handling:
 * - Reader modes use own clean stylesheet (no site CSS)
 * - Replica mode prunes irrelevant CSS (animations, @font-face, screen-only media)
 *
 * IMPORTANT LIMITATIONS:
 * - Paywalls / cookie-gated content cannot be bypassed.
 * - Some sites block UrlFetchApp (403/451). We try browser-ish headers + cache fallbacks.
 * - HtmlService PDF conversion is not a full browser; some modern CSS may not render 1:1.
 *********************************/

const PDF_AI_READER_RESPONSE_SCHEMA = {
  type: "object",
  properties: {
    title:     { type: "string" },
    author:    { type: "string" },
    date:      { type: "string" },
    body_html: { type: "string" }
  },
  required: ["title", "author", "date", "body_html"]
};

const PDF_MIN_ARTICLE_WORDS = 110;

// ✅ Put a Drive folder to store PDFs (recommended)
const PDF_FOLDER_ID = "PASTE_PDF_FOLDER_ID_HERE"; // optional

const PDF_USER_AGENT = BROWSER_USER_AGENT;

/**
 * Public UI endpoint (use from your web app / sidebar)
 */
function ui_makeArticlePdfFromUrl_v2(url) {
  try {
    const res = pdf_makeArticlePdf_(url, pdf_defaultEmailOpts_());
    return {
      ok: true,
      message: "PDF created",
      title: res.title,
      fileId: res.fileId || null,
      fileUrl: res.fileUrl || null,
      pdfName: res.pdfName
    };
  } catch (err) {
    return { ok: false, message: String(err && err.message ? err.message : err) };
  }
}

/**
 * Recommended defaults when generating PDFs for email attachments.
 * (Good likeness without exploding PDF size.)
 */
function pdf_defaultEmailOpts_() {
  return {
    mode: "replica",              // "replica" | "reader"
    replicaScope: "article",      // "article" | "full"
    inlineImages: true,
    inlineCss: true,
    inlineCssBgImages: true,      // inline small background images in CSS (helps likeness)
    hideCommonJunk: true,         // CSS hide for ads/nav/subscribe overlays (best-effort)

    // Caps / safety
    maxImages: 10,
    maxImageBytes: 650000,        // ~650KB per image
    maxTotalInlineImageBytes: 3500000, // total bytes across ALL inlined images (avoid giant HTML)
    maxCssFiles: 4,
    maxCssBytes: 260000,
    maxCssImports: 3,
    maxCssBgImages: 10,
    maxCssBgImageBytes: 120000,   // background images are usually small icons/textures
    maxHtmlChars: 1800000         // if HTML grows beyond this, we fallback down
  };
}

/**
 * Core: Make an offline PDF for an article URL.
 * Returns: { pdfBlob, pdfName, title, fileId?, fileUrl? }
 */
function pdf_makeArticlePdf_(url, opts) {
  opts = Object.assign(pdf_defaultEmailOpts_(), opts || {});

  const normalizedUrl = pdf_normalizeUrl_(url);
  var fetched;
  var archiveUrl = null;

  try {
    fetched = pdf_fetchHtml_(normalizedUrl);
  } catch (fetchErr) {
    // All fetch sources exhausted — try Archive.org Save Page Now as last resort
    archiveUrl = pdf_tryArchiveOrgSave_(normalizedUrl);
    if (archiveUrl) {
      try { fetched = pdf_fetchHtml_(archiveUrl); } catch (e) { /* fall through */ }
    }
    if (!fetched || !fetched.html || fetched.html.length < 200) {
      throw new Error("Failed to fetch article from all sources. URL: " + normalizedUrl +
        (archiveUrl ? " (also tried Archive.org)" : ""));
    }
  }

  // If fetch returned very little content, try Archive.org before giving up
  if (fetched.html.length < 200 && !archiveUrl) {
    archiveUrl = pdf_tryArchiveOrgSave_(normalizedUrl);
    if (archiveUrl) {
      try {
        var archiveFetched = pdf_fetchHtml_(archiveUrl);
        if (archiveFetched.html && archiveFetched.html.length > fetched.html.length) {
          fetched = archiveFetched;
        }
      } catch (e) { /* keep original */ }
    }
  }

  const baseUrl = fetched.finalUrl || normalizedUrl;
  var meta = pdf_extractMeta_(fetched.html, baseUrl);
  const title = meta.title || "Article";
  const pdfName = safeFilename_(title, "Article") + ".pdf";

  // Fallback ladder: plain reader → AI reader → replica(article) → replica(full-lite)

  // 1) Plain reader mode (clean template, deterministic content preservation)
  try {
    var readerHtml = pdf_renderReaderHtml_(fetched.html, baseUrl, meta, Object.assign({}, opts, { mode: "reader" }));
    var pdfBlob1 = pdf_htmlToPdfBlob_(readerHtml, pdfName);
    return pdf_maybeSave_(pdfBlob1, pdfName, title, meta.siteName || "");
  } catch (e1) {
    Logger.log("pdf_makeArticlePdf_: Reader mode failed, trying AI reader. " + (e1.message || e1));
  }

  // 2) AI-powered reader mode (only if deterministic extraction was not usable)
  if (typeof aiGenerateText_ === "function") {
    try {
      var aiReaderHtml = pdf_renderAiReaderHtml_(fetched.html, baseUrl, meta, opts);
      if (aiReaderHtml) {
        var pdfBlob0 = pdf_htmlToPdfBlob_(aiReaderHtml, pdfName);
        return pdf_maybeSave_(pdfBlob0, pdfName, title, meta.siteName || "");
      }
    } catch (e0) {
      Logger.log("pdf_makeArticlePdf_: AI reader failed, falling back. " + (e0.message || e0));
    }
  }

  // 3) Replica (article scope)
  try {
    var replicaHtml = pdf_renderReplicaHtml_(fetched.html, baseUrl, meta, opts);
    var pdfBlob2 = pdf_htmlToPdfBlob_(replicaHtml, pdfName);
    return pdf_maybeSave_(pdfBlob2, pdfName, title, meta.siteName || "");
  } catch (e2) {
    // continue
  }

  // 4) Replica full-lite (last resort with actual content)
  var lite = Object.assign({}, opts, {
    replicaScope: "full",
    inlineCssBgImages: false,
    maxImages: Math.min(opts.maxImages || 10, 6),
    maxCssFiles: Math.min(opts.maxCssFiles || 4, 2),
    maxTotalInlineImageBytes: Math.min(opts.maxTotalInlineImageBytes || 3500000, 2000000)
  });
  var replicaLiteHtml = pdf_renderReplicaHtml_(fetched.html, baseUrl, meta, lite);
  var pdfBlob3 = pdf_htmlToPdfBlob_(replicaLiteHtml, pdfName);
  return pdf_maybeSave_(pdfBlob3, pdfName, title, meta.siteName || "");
}

function pdf_maybeSave_(pdfBlob, pdfName, title, siteName) {
  let fileId = null, fileUrl = null;
  if (PDF_FOLDER_ID && PDF_FOLDER_ID !== "PASTE_PDF_FOLDER_ID_HERE") {
    const folder = DriveApp.getFolderById(PDF_FOLDER_ID);
    const file = folder.createFile(pdfBlob.setName(pdfName));
    fileId = file.getId();
    fileUrl = file.getUrl();
  }
  return { pdfBlob, pdfName, title, siteName, fileId, fileUrl };
}

/* =========================
 * Fetch + URL Normalisation
 * ========================= */

function pdf_normalizeUrl_(url) {
  if (!url) throw new Error("Missing URL");
  let u = sanitizeHttpUrl_(url);

  // Menlo Safe wrapping:
  // https://safe.menlosecurity.com/https://example.com/path
  u = u.replace(/^safehttps:\/\//i, "https://");
  const menloIdx = u.indexOf("safe.menlosecurity.com/");
  if (menloIdx >= 0) {
    const httpsIdx = u.indexOf("https://", menloIdx);
    if (httpsIdx >= 0) u = u.slice(httpsIdx);
  }

  if (!/^https?:\/\//i.test(u)) u = "https://" + u;
  return u;
}

function pdf_fetchHtml_(url) {
  // Use the shared fallback chain: direct → Google Cache → Wayback Machine
  // (defined in articlefetch.gs). Falls back to direct-only if unavailable.
  if (typeof fetchHtmlWithFallbacks_ === "function") {
    var result = fetchHtmlWithFallbacks_(url);
    if (result.source === "none" && (!result.html || result.html.length < 200)) {
      throw new Error("Failed to fetch article (all sources exhausted). URL: " + url);
    }
    return { html: result.html || "", code: result.httpCode || 200, finalUrl: url };
  }

  // Fallback: direct fetch only (if articlefetch.gs is not loaded)
  const resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      "User-Agent": PDF_USER_AGENT,
      "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
      "Accept-Language": "en-GB,en;q=0.9",
      "Cache-Control": "no-cache"
    }
  });

  const code = resp.getResponseCode();
  const finalUrl = (resp.getFinalUrl && resp.getFinalUrl()) ? resp.getFinalUrl() : url;
  const html = resp.getContentText();

  if (code >= 400) {
    if (!html || html.length < 200) throw new Error(`Failed to fetch article (HTTP ${code}). URL: ${finalUrl}`);
  }

  return { html, code, finalUrl };
}

/* =========================
 * Meta + Extraction
 * ========================= */

function pdf_extractMeta_(html, baseUrl) {
  const meta = {
    title: pdf_findMeta_(html, /property=["']og:title["']/i) || pdf_findTag_(html, /<title[^>]*>([\s\S]*?)<\/title>/i),
    siteName: pdf_findMeta_(html, /property=["']og:site_name["']/i),
    author: pdf_findMeta_(html, /name=["']author["']/i) || pdf_findMeta_(html, /property=["']article:author["']/i),
    publishedTime:
      pdf_findMeta_(html, /property=["']article:published_time["']/i) ||
      pdf_findMeta_(html, /name=["']pubdate["']/i) ||
      pdf_findMeta_(html, /name=["']date["']/i),
    description: pdf_findMeta_(html, /name=["']description["']/i) || pdf_findMeta_(html, /property=["']og:description["']/i),
    canonical: pdf_findLinkHref_(html, /rel=["']canonical["']/i) || baseUrl,
    ogImage: pdf_findMeta_(html, /property=["']og:image["']/i)
  };

  Object.keys(meta).forEach(k => {
    if (typeof meta[k] === "string") meta[k] = decodeHtmlEntities_(meta[k]).trim();
  });

  if (meta.ogImage) {
    try { meta.ogImage = new URL(meta.ogImage, baseUrl).href; } catch (e) {}
  }
  if (meta.canonical) {
    try { meta.canonical = new URL(meta.canonical, baseUrl).href; } catch (e) {}
  }

  return meta;
}

function pdf_findMeta_(html, attrRegex) {
  const re = new RegExp(`<meta[^>]*${attrRegex.source}[^>]*content=["']([^"']+)["'][^>]*>`, "i");
  const m = html.match(re);
  return m ? m[1] : "";
}

function pdf_findLinkHref_(html, attrRegex) {
  const re = new RegExp(`<link[^>]*${attrRegex.source}[^>]*href=["']([^"']+)["'][^>]*>`, "i");
  const m = html.match(re);
  return m ? m[1] : "";
}

function pdf_findTag_(html, re) {
  const m = html.match(re);
  if (!m) return "";
  return pdf_stripTags_(m[1] || "").trim();
}

/* =========================
 * AI-Powered Reader Mode
 * ========================= */

/**
 * Uses the LLM to extract and clean article content, then renders into a
 * controlled reader template. Produces consistently clean, well-formatted PDFs.
 * Returns null if the AI extraction doesn't yield enough content.
 */
function pdf_renderAiReaderHtml_(rawHtml, baseUrl, meta, opts) {
  // Prefer the deterministic article extractor as the AI source. It is usually
  // more complete than whole-page text flattening and reduces drift to related items.
  var extractedHtml = pdf_extractArticleHtml_(rawHtml);
  var rawText = articlePlainText_(extractedHtml || "");

  if (!rawText && typeof extractReadableText_ === "function") {
    rawText = extractReadableText_(rawHtml);
  }
  if (!rawText) {
    rawText = pdf_stripTags_(pdf_extractBodyInner_(rawHtml) || "");
    rawText = rawText.replace(/\s+/g, " ").trim();
  }

  if (!rawText || rawText.length < 200) return null;

  // Cap text sent to AI (avoid token limits)
  var textForAi = rawText.length > 10000 ? rawText.slice(0, 10000) + " ..." : rawText;

  var prompt =
    'You are an article content extractor. Given the raw text below extracted from a news article webpage, ' +
    'produce a clean, well-structured version of the article content.\n\n' +
     'Return a JSON object with these fields:\n' +
     '- "title": the article headline (string)\n' +
     '- "author": the author name if identifiable, or "" (string)\n' +
     '- "date": the publication date if identifiable, or "" (string)\n' +
     '- "body_html": the full article body as clean HTML. Use <p> for paragraphs, <h2>/<h3> for subheadings, ' +
     '<blockquote> for quotes, <ul>/<li> for lists. Strip all navigation, ads, related articles, ' +
      'subscription prompts, cookie notices, and other non-article content. (string)\n\n' +
     'IMPORTANT: Preserve all substantive article paragraphs in their original order. Do not summarize, condense, or omit article paragraphs.\n' +
     'Only return article content. Do not add commentary or analysis.\n' +
     'If the text appears to be a paywall page, login page, or error page, set body_html to "".\n\n' +
     '--- RAW TEXT ---\n' + textForAi;

  var jsonText = aiGenerateJson_(prompt, {
    model: getAiModel_(getAiProvider_(), null),
    temperature: 0.1,
    maxOutputTokens: 4000,
    responseSchema: PDF_AI_READER_RESPONSE_SCHEMA
  });

  var parsed = safeParseJsonObject_(jsonText);
  if (!parsed || !parsed.body_html || parsed.body_html.length < 100) return null;

  // Use AI-extracted fields, falling back to meta-extracted ones
  var aiTitle = (parsed.title || "").trim() || meta.title || "Article";
  var aiAuthor = (parsed.author || "").trim() || meta.author || "";
  var aiDate = (parsed.date || "").trim() || meta.publishedTime || "";

  var content = parsed.body_html;
  var sourceWordCount = pdf_wordCount_(rawText);
  var aiWordCount = pdf_wordCount_(articlePlainText_(content));

  // If the AI shortened the article materially or drifted to the wrong headline,
  // reject it and let the deterministic / replica paths handle the PDF.
  if (sourceWordCount >= 180 && aiWordCount < Math.max(120, Math.floor(sourceWordCount * 0.65))) {
    throw new Error("AI reader output too short for source article.");
  }
  if (meta.title && parsed.title && pdf_titleSimilarity_(parsed.title, meta.title) < 0.45) {
    throw new Error("AI reader title drifted from page title.");
  }

  // Inline images if requested (from the original HTML, applied to AI output)
  if (opts.inlineImages) content = pdf_inlineImages_(content, baseUrl, opts);

  var bylineBits = [];
  if (meta.siteName) bylineBits.push(meta.siteName);
  if (aiAuthor) bylineBits.push(aiAuthor);
  if (aiDate) bylineBits.push(aiDate);
  var byline = bylineBits.join(" \u00B7 ");

  return '<!doctype html>\n<html>\n<head>\n' +
    '  <meta charset="utf-8">\n' +
    '  <base href="' + pdf_escapeAttr_(baseUrl) + '">\n' +
    '  <style>\n' +
    '    @page { margin: 18mm 16mm; }\n' +
    '    body { font-family: Georgia, "Times New Roman", serif; line-height: 1.6; color: #1a1a1a; }\n' +
    '    .wrap { max-width: 860px; margin: 0 auto; padding: 0 12px; }\n' +
    '    h1 { font-family: Arial, Helvetica, sans-serif; font-size: 26px; line-height: 1.25; margin: 0 0 8px; color: #111; }\n' +
    '    .meta { font-family: Arial, Helvetica, sans-serif; font-size: 11px; color: #666; margin-bottom: 16px; padding-bottom: 12px; border-bottom: 1px solid #ddd; }\n' +
    '    .meta a { color: #666; text-decoration: none; }\n' +
    '    .deck { font-size: 15px; color: #444; margin: 0 0 16px; font-style: italic; }\n' +
    '    img { max-width: 100%; height: auto; margin: 8px 0; }\n' +
    '    figure { margin: 14px 0; }\n' +
    '    figcaption { font-size: 11px; color: #888; margin-top: 4px; }\n' +
    '    p { margin: 0 0 12px; }\n' +
    '    h2, h3 { font-family: Arial, Helvetica, sans-serif; margin: 22px 0 10px; color: #222; }\n' +
    '    blockquote { margin: 14px 0; padding: 8px 14px; border-left: 3px solid #ccc; color: #444; background: #fafafa; }\n' +
    '    hr { border: none; border-top: 1px solid #eee; margin: 20px 0; }\n' +
    '    ul, ol { margin: 0 0 12px; padding-left: 24px; }\n' +
    '    li { margin-bottom: 4px; }\n' +
    '    a { color: #0b57d0; text-decoration: none; }\n' +
    '    .source-note { font-family: Arial, Helvetica, sans-serif; font-size: 10px; color: #999; margin-top: 24px; padding-top: 8px; border-top: 1px solid #eee; }\n' +
    '  </style>\n' +
    '</head>\n<body>\n  <div class="wrap">\n' +
    '    <h1>' + escapeHtml_(aiTitle) + '</h1>\n' +
    '    <div class="meta">\n' +
    (byline ? '      ' + escapeHtml_(byline) + '<br>\n' : '') +
    '      <a href="' + pdf_escapeAttr_(meta.canonical || baseUrl) + '">' + escapeHtml_(meta.canonical || baseUrl) + '</a>\n' +
    '    </div>\n' +
    (meta.description ? '    <p class="deck">' + escapeHtml_(meta.description) + '</p>\n' : '') +
    (meta.ogImage ? '    <figure><img src="' + pdf_escapeAttr_(meta.ogImage) + '"></figure>\n' : '') +
    '    <hr>\n' +
    '    <div class="article">' + content + '</div>\n' +
    '    <div class="source-note">Offline copy generated from ' + escapeHtml_(meta.canonical || baseUrl) + '</div>\n' +
    '  </div>\n</body>\n</html>';
}

function pdf_titleSimilarity_(a, b) {
  var aa = pdf_titleTokens_(a);
  var bb = pdf_titleTokens_(b);
  if (!aa.length || !bb.length) return 1;

  var aSet = {};
  var bSet = {};
  for (var i = 0; i < aa.length; i++) aSet[aa[i]] = true;
  for (var j = 0; j < bb.length; j++) bSet[bb[j]] = true;

  var overlap = 0;
  Object.keys(aSet).forEach(function(token) {
    if (bSet[token]) overlap++;
  });

  return overlap / Math.max(Object.keys(aSet).length, Object.keys(bSet).length, 1);
}

function pdf_titleTokens_(s) {
  return String(s || "")
    .toLowerCase()
    .replace(/&/g, " and ")
    .replace(/[^a-z0-9\s]+/g, " ")
    .split(/\s+/)
    .filter(function(token) {
      return token && token.length > 2 && !/^(the|and|for|with|from|that|this|into|their|your|about)$/.test(token);
    });
}

/* =========================
 * Text-Density Article Extraction (Readability-style)
 * ========================= */

/**
 * Improved article extraction using text-density scoring.
 * Scores candidate blocks by text density and link density,
 * preferring blocks with lots of text and few links (typical of article bodies).
 */
function pdf_extractArticleByDensity_(html) {
  var h = String(html);

  // Strip noise first
  h = h.replace(/<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>/gi, "");
  h = h.replace(/<style\b[^<]*(?:(?!<\/style>)<[^<]*)*<\/style>/gi, "");
  h = h.replace(/<!--[\s\S]*?-->/g, "");
  h = h.replace(/<(nav|footer|aside|header|form)\b[^>]*>[\s\S]*?<\/\1>/gi, "");

  // Collect candidate blocks: <article>, <main>, <div>, <section>
  var candidates = [];

  // Priority containers first
  var articleMatch = h.match(/<article\b[^>]*>([\s\S]*?)<\/article>/i);
  if (articleMatch && articleMatch[1]) {
    var articleCandidate = pdf_buildDensityCandidate_(articleMatch[1], true);
    if (articleCandidate.score.textLen > 200) candidates.push(articleCandidate);
  }

  var mainMatch = h.match(/<main\b[^>]*>([\s\S]*?)<\/main>/i);
  if (mainMatch && mainMatch[1]) {
    var mainCandidate = pdf_buildDensityCandidate_(mainMatch[1], true);
    if (mainCandidate.score.textLen > 200) candidates.push(mainCandidate);
  }

  // Generic block containers with content-ish attributes
  var blockRe = /<(div|section)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
  var m;
  while ((m = blockRe.exec(h)) !== null) {
    var attrs = m[2] || "";
    var inner = m[3] || "";

    // Only consider blocks with content-ish class/id names or substantial text
    var hasContentAttr = /(?:class|id)=["'][^"']*(content|article|post|story|entry|main|body|text|prose)[^"']*["']/i.test(attrs);
    var densityCandidate = pdf_buildDensityCandidate_(inner, hasContentAttr);
    var blockScore = densityCandidate.score;

    if (blockScore.textLen < 200) continue;
    if (!hasContentAttr && blockScore.textLen < 500) continue;

    candidates.push(densityCandidate);
  }

  return pdf_pickDensityCandidateHtml_(candidates);
}

/**
 * Compute text density metrics for an HTML chunk.
 * Returns { textLen, htmlLen, density, linkDensity }.
 */
function pdf_densityScore_(html) {
  var h = String(html);
  var htmlLen = h.length || 1;

  // Extract all text (strip tags)
  var text = h.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
  var textLen = text.length;

  // Extract text inside <a> tags
  var linkText = "";
  h.replace(/<a\b[^>]*>([\s\S]*?)<\/a>/gi, function(m, inner) {
    linkText += inner.replace(/<[^>]+>/g, " ") + " ";
    return m;
  });
  var linkTextLen = linkText.replace(/\s+/g, " ").trim().length;

  return {
    textLen: textLen,
    htmlLen: htmlLen,
    density: textLen / htmlLen,
    linkDensity: textLen > 0 ? linkTextLen / textLen : 1
  };
}

function pdf_buildDensityCandidate_(html, hasContentAttr) {
  var score = pdf_densityScore_(html);
  var paragraphCount = (String(html).match(/<(p|li|blockquote)\b/gi) || []).length;
  var truncated = isLikelyTruncatedArticleText_(html);

  var composite = score.density * (1 - score.linkDensity) + Math.min(score.textLen / 5000, 0.5);
  if (hasContentAttr) composite += 0.15;
  if (paragraphCount) composite += Math.min(paragraphCount / 40, 0.25);
  if (truncated) composite -= 1.5;

  return {
    html: html,
    score: score,
    truncated: truncated,
    composite: composite
  };
}

function pdf_pickDensityCandidateHtml_(candidates) {
  if (!candidates || !candidates.length) return "";

  candidates.sort(function(a, b) {
    if (b.composite !== a.composite) return b.composite - a.composite;
    return b.score.textLen - a.score.textLen;
  });

  for (var i = 0; i < candidates.length; i++) {
    if (!candidates[i].truncated) return pdf_sanitizeContentHtml_(candidates[i].html);
  }

  return pdf_sanitizeContentHtml_(candidates[0].html);
}

function pdf_extractStructuredArticleHtml_(html) {
  var raw = String(html || "");
  if (!raw) return "";

  var texts = [];
  var jsonLdRe = /<script\b[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  var match;

  while ((match = jsonLdRe.exec(raw)) !== null) {
    var block = String(match[1] || "").trim();
    if (!block) continue;

    var parsed = null;
    try {
      parsed = JSON.parse(block);
    } catch (e) {
      parsed = safeParseJsonObject_(block);
    }
    if (!parsed) continue;
    pdf_collectStructuredArticleTexts_(parsed, texts);
  }

  var articleBodyRe = /"articleBody"\s*:\s*"((?:\\.|[^"\\])*)"/g;
  while ((match = articleBodyRe.exec(raw)) !== null) {
    pdf_pushStructuredArticleText_(texts, pdf_decodeJsonStringLiteral_(match[1]));
  }

  var bestHtml = "";
  var bestScore = -1;

  for (var i = 0; i < texts.length; i++) {
    var candidateHtml = pdf_plainTextToArticleHtml_(texts[i]);
    if (!candidateHtml) continue;

    var wc = pdf_wordCount_(candidateHtml);
    if (wc < PDF_MIN_ARTICLE_WORDS) continue;

    var plain = articlePlainText_(texts[i]);
    var candidateScore = plain.length;
    if (isLikelyTruncatedArticleText_(plain)) candidateScore -= 5000;

    if (candidateScore > bestScore) {
      bestScore = candidateScore;
      bestHtml = candidateHtml;
    }
  }

  return bestHtml;
}

function pdf_collectStructuredArticleTexts_(node, out) {
  if (node == null) return;

  if (Array.isArray(node)) {
    for (var i = 0; i < node.length; i++) pdf_collectStructuredArticleTexts_(node[i], out);
    return;
  }

  if (typeof node !== "object") return;

  var typeValue = String(node["@type"] || node.type || "").toLowerCase();
  var isArticleish = /(article|newsarticle|reportagenewsarticle|analysisnewsarticle|blogposting)/.test(typeValue);

  if (isArticleish || typeof node.articleBody === "string") {
    pdf_pushStructuredArticleText_(out, node.articleBody);
    if (isArticleish) {
      pdf_pushStructuredArticleText_(out, node.text);
      pdf_pushStructuredArticleText_(out, node.description);
    }
  }

  var keys = Object.keys(node);
  for (var k = 0; k < keys.length; k++) {
    if (keys[k] === "@context") continue;
    pdf_collectStructuredArticleTexts_(node[keys[k]], out);
  }
}

function pdf_pushStructuredArticleText_(out, value) {
  var plain = articlePlainText_(decodeHtmlEntities_(String(value || "")).replace(/\\r\\n/g, "\n").replace(/\\n/g, "\n"));
  if (plain && plain.length > 200) out.push(plain);
}

function pdf_decodeJsonStringLiteral_(raw) {
  if (!raw) return "";
  try {
    return JSON.parse('"' + raw + '"');
  } catch (e) {
    return String(raw)
      .replace(/\\"/g, '"')
      .replace(/\\n/g, "\n")
      .replace(/\\r/g, "")
      .replace(/\\\\/g, "\\");
  }
}

function pdf_plainTextToArticleHtml_(text) {
  var plain = decodeHtmlEntities_(String(text || "")).replace(/\r/g, "").trim();
  if (!plain) return "";

  if (/<(p|h2|h3|blockquote|ul|ol|li)\b/i.test(plain)) {
    return pdf_sanitizeContentHtml_(plain);
  }

  var splitter = plain.indexOf("\n\n") >= 0 ? /\n{2,}/ : /\n+/;
  var parts = plain.split(splitter).map(function(part) { return String(part || "").trim(); }).filter(Boolean);
  if (!parts.length) return "";

  return parts.map(function(part) {
    var singleLine = part.replace(/\n+/g, " ").trim();
    if (/^[A-Z0-9][A-Z0-9\s,'’:&\/-]{3,120}$/.test(singleLine) && singleLine === singleLine.toUpperCase()) {
      return "<h2>" + escapeHtml_(singleLine) + "</h2>";
    }
    return "<p>" + escapeHtml_(part).replace(/\n/g, "<br>") + "</p>";
  }).join("\n");
}

/* =========================
 * Archive.org Save Page Now Fallback
 * ========================= */

/**
 * Attempts to save a page via Archive.org's Save Page Now API.
 * Returns the archived URL if successful, null otherwise.
 */
function pdf_tryArchiveOrgSave_(url) {
  try {
    var saveUrl = "https://web.archive.org/save/" + url;
    var resp = UrlFetchApp.fetch(saveUrl, {
      method: "get",
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        "User-Agent": PDF_USER_AGENT,
        "Accept": "text/html,*/*"
      }
    });
    var code = resp.getResponseCode();
    if (code >= 200 && code < 400) {
      var finalUrl = (resp.getFinalUrl && resp.getFinalUrl()) ? resp.getFinalUrl() : null;
      if (finalUrl && finalUrl.indexOf("web.archive.org") >= 0) {
        return finalUrl;
      }
      // Check response headers for the archived URL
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
    Logger.log("pdf_tryArchiveOrgSave_: error for " + url + ": " + (e.message || e));
    return null;
  }
}

/* =========================
 * Rendering (Replica / Reader)
 * ========================= */

function pdf_renderReplicaHtml_(rawHtml, baseUrl, meta, opts) {
  let html = String(rawHtml);

  // Remove scripts/iframes/noscripts (PDF conversion can choke on these)
  html = pdf_stripHeavyTags_(html);

  const htmlOpen = pdf_captureTagOpen_(html, "html") || "<html>";
  const bodyOpen = pdf_captureTagOpen_(html, "body") || "<body>";

  // Extract head inner HTML (keep site styles as much as possible)
  const headInner = pdf_extractHeadInner_(html);

  // Extract article body if replicaScope=article, else use body inner
  let bodyInner;
  if ((opts.replicaScope || "article") === "article") {
    bodyInner = pdf_extractArticleHtml_(html) || pdf_extractBodyInner_(html) || "";
  } else {
    bodyInner = pdf_extractBodyInner_(html) || "";
  }

  // Inline CSS links into a combined <style> (best-effort)
  let cssCombined = "";
  if (opts.inlineCss) {
    cssCombined = pdf_fetchAndInlineCss_(headInner, baseUrl, opts);
  }

  // Inject print constraints + optional junk-hiding
  const injectedCss = pdf_buildInjectedCss_(opts);

  // Build a controlled document:
  // - keep original html/body attributes (classes/data-theme can matter)
  // - keep head inner
  // - add base + injected CSS + inlined CSS
  let out = `
<!doctype html>
${htmlOpen}
<head>
  <meta charset="utf-8">
  <base href="${pdf_escapeAttr_(baseUrl)}">
  ${headInner || ""}
  ${injectedCss}
  ${cssCombined ? `<style>\n${cssCombined}\n</style>` : ""}
</head>
${bodyOpen}
  ${pdf_replicaHeaderBanner_(meta, baseUrl)}
  <div id="FS_REPLICA_ROOT">
    ${bodyInner || ""}
  </div>
</body>
</html>
`.trim();

  // Inline images inside the reconstructed document
  if (opts.inlineImages) out = pdf_inlineImages_(out, baseUrl, opts);

  // Optional: inline background images in *inline style=""* attributes too
  if (opts.inlineCssBgImages) out = pdf_inlineStyleBackgroundImages_(out, baseUrl, opts);

  // Guardrail: if HTML becomes too huge, throw so we drop to the fallback ladder
  if (opts.maxHtmlChars && out.length > opts.maxHtmlChars) {
    throw new Error(`Replica HTML too large (${out.length} chars). Falling back.`);
  }

  return out;
}

function pdf_buildInjectedCss_(opts) {
  const hideJunk = opts.hideCommonJunk
    ? `
/* best-effort hide of common junk */
header, nav, footer, aside { display: none !important; }
[class*="subscribe"], [id*="subscribe"],
[class*="paywall"], [id*="paywall"],
[class*="newsletter"], [id*="newsletter"],
[class*="modal"], [id*="modal"],
[class*="popup"], [id*="popup"],
[class*="overlay"], [id*="overlay"],
[class*="cookie"], [id*="cookie"],
[class*="ad-"], [id*="ad-"],
[class*="ads"], [id*="ads"],
[class*="promo"], [id*="promo"],
[class*="banner"], [id*="banner"]
{ display: none !important; }
`
    : "";

  return `
<style>
  @page { margin: 18mm 14mm; }
  html, body { width: 100%; }
  body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  img, video { max-width: 100% !important; height: auto !important; }
  a { color: inherit; text-decoration: none; }
  /* avoid fixed elements covering content */
  * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  [style*="position:fixed"], [style*="position: fixed"] { position: static !important; }
  ${hideJunk}
</style>
`.trim();
}

function pdf_replicaHeaderBanner_(meta, baseUrl) {
  // Small banner helps when article-only extraction loses the visible headline block.
  // Kept minimal so it doesn't “ruin” replica styling.
  const title = meta && meta.title ? meta.title : "";
  const site = meta && meta.siteName ? meta.siteName : "";
  const href = (meta && meta.canonical) ? meta.canonical : baseUrl;

  if (!title) return "";

  return `
<div style="font-family:Arial,sans-serif;margin:0 0 12px 0;padding:10px 12px;border-bottom:1px solid #ddd;">
  <div style="font-size:18px;font-weight:700;margin-bottom:4px;">${escapeHtml_(title)}</div>
  <div style="font-size:12px;color:#666;">
    ${site ? escapeHtml_(site) + " · " : ""}
    <a href="${pdf_escapeAttr_(href)}">${escapeHtml_(href)}</a>
  </div>
</div>
`.trim();
}

function pdf_renderReaderHtml_(rawHtml, baseUrl, meta, opts) {
  const articleHtml = pdf_extractArticleHtml_(rawHtml);
  let content = articleHtml || "<p>(Unable to extract article body. Showing link only.)</p>";

  if (opts.inlineImages) content = pdf_inlineImages_(content, baseUrl, opts);

  const title = meta.title || "Article";
  const bylineBits = [];
  if (meta.siteName) bylineBits.push(meta.siteName);
  if (meta.author) bylineBits.push(meta.author);
  if (meta.publishedTime) bylineBits.push(meta.publishedTime);
  const byline = bylineBits.join(" · ");

  return `
<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <base href="${pdf_escapeAttr_(baseUrl)}">
  <style>
    @page { margin: 18mm 16mm; }
    body { font-family: Georgia, "Times New Roman", serif; line-height: 1.55; color: #111; }
    .wrap { max-width: 900px; margin: 0 auto; }
    h1 { font-family: Arial, sans-serif; font-size: 28px; line-height: 1.2; margin: 0 0 8px; }
    .meta { font-family: Arial, sans-serif; font-size: 12px; color: #666; margin-bottom: 14px; }
    .meta a { color: #666; text-decoration: none; }
    .deck { font-size: 15px; color: #333; margin: 0 0 16px; }
    img { max-width: 100%; height: auto; }
    figure { margin: 14px 0; }
    figcaption { font-size: 12px; color: #666; }
    p { margin: 0 0 12px; }
    h2, h3 { font-family: Arial, sans-serif; margin: 20px 0 10px; }
    blockquote { margin: 14px 0; padding-left: 12px; border-left: 3px solid #ddd; color: #444; }
    hr { border: none; border-top: 1px solid #eee; margin: 18px 0; }
    a { color: #0b57d0; }
  </style>
</head>
<body>
  <div class="wrap">
    <h1>${escapeHtml_(title)}</h1>
    <div class="meta">
      ${byline ? escapeHtml_(byline) + "<br>" : ""}
      <a href="${pdf_escapeAttr_(meta.canonical || baseUrl)}">${escapeHtml_(meta.canonical || baseUrl)}</a>
    </div>
    ${meta.description ? `<p class="deck">${escapeHtml_(meta.description)}</p>` : ""}
    ${meta.ogImage ? `<figure><img src="${pdf_escapeAttr_(meta.ogImage)}"></figure>` : ""}
    <hr>
    <div class="article">${content}</div>
  </div>
</body>
</html>
`.trim();
}

/* =========================
 * Extract / Sanitize helpers
 * ========================= */

function pdf_stripHeavyTags_(html) {
  let h = String(html);
  h = h.replace(/<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>/gi, "");
  h = h.replace(/<noscript\b[^<]*(?:(?!<\/noscript>)<[^<]*)*<\/noscript>/gi, "");
  h = h.replace(/<iframe\b[^>]*>[\s\S]*?<\/iframe>/gi, "");
  // Remove videos (often heavy / broken in PDF)
  h = h.replace(/<video\b[^>]*>[\s\S]*?<\/video>/gi, "");
  return h;
}

function pdf_captureTagOpen_(html, tagName) {
  const re = new RegExp(`<${tagName}\\b[^>]*>`, "i");
  const m = String(html).match(re);
  return m ? m[0] : "";
}

function pdf_extractHeadInner_(html) {
  const m = String(html).match(/<head\b[^>]*>([\s\S]*?)<\/head>/i);
  return m ? m[1] : "";
}

function pdf_extractBodyInner_(html) {
  const m = String(html).match(/<body\b[^>]*>([\s\S]*?)<\/body>/i);
  return m ? m[1] : "";
}

function pdf_extractArticleHtml_(html) {
  var fallback = "";

  // Try density-based extraction first (more robust)
  var densityResult = pdf_extractArticleByDensity_(html);
  if (densityResult && pdf_wordCount_(densityResult) >= PDF_MIN_ARTICLE_WORDS) {
    if (!isLikelyTruncatedArticleText_(densityResult)) return densityResult;
    fallback = densityResult;
  }

  // Structured data often contains the full body even when the visible page is
  // collapsed behind a teaser / "continue reading" gate.
  var structuredResult = pdf_extractStructuredArticleHtml_(html);
  if (structuredResult && pdf_wordCount_(structuredResult) >= PDF_MIN_ARTICLE_WORDS) {
    if (!isLikelyTruncatedArticleText_(structuredResult)) return structuredResult;
    if (!fallback || pdf_wordCount_(structuredResult) > pdf_wordCount_(fallback)) fallback = structuredResult;
  }

  // Fallback: legacy regex-based extraction
  let h = String(html);

  h = h.replace(/<style\b[^<]*(?:(?!<\/style>)<[^<]*)*<\/style>/gi, "");
  h = h.replace(/<!--([\s\S]*?)-->/g, "");

  const art = h.match(/<article\b[^>]*>([\s\S]*?)<\/article>/i);
  if (art && art[1] && pdf_wordCount_(art[1]) >= PDF_MIN_ARTICLE_WORDS) {
    const cleanArticle = pdf_sanitizeContentHtml_(art[1]);
    if (!isLikelyTruncatedArticleText_(cleanArticle)) return cleanArticle;
    if (!fallback || pdf_wordCount_(cleanArticle) > pdf_wordCount_(fallback)) fallback = cleanArticle;
  }

  const main = h.match(/<main\b[^>]*>([\s\S]*?)<\/main>/i);
  if (main && main[1] && pdf_wordCount_(main[1]) >= PDF_MIN_ARTICLE_WORDS) {
    const cleanMain = pdf_sanitizeContentHtml_(main[1]);
    if (!isLikelyTruncatedArticleText_(cleanMain)) return cleanMain;
    if (!fallback || pdf_wordCount_(cleanMain) > pdf_wordCount_(fallback)) fallback = cleanMain;
  }

  // content-ish div/section
  const candidates = [];
  const re = /<(div|section)\b[^>]*(class|id)=["'][^"']*(content|article|post|story|main|body|entry|page)[^"']*["'][^>]*>([\s\S]*?)<\/\1>/gi;
  let m;
  while ((m = re.exec(h)) !== null) {
    const chunk = m[4] || "";
    const cleanChunk = pdf_sanitizeContentHtml_(chunk);
    const wc = pdf_wordCount_(cleanChunk);
    if (wc >= PDF_MIN_ARTICLE_WORDS) {
      candidates.push({
        wc,
        chunk: cleanChunk,
        truncated: isLikelyTruncatedArticleText_(cleanChunk)
      });
    }
  }
  if (candidates.length) {
    candidates.sort((a, b) => {
      if (a.truncated !== b.truncated) return a.truncated ? 1 : -1;
      return b.wc - a.wc;
    });
    return candidates[0].chunk;
  }

  return fallback || "";
}

function pdf_sanitizeContentHtml_(contentHtml) {
  let c = String(contentHtml);

  c = c.replace(/<(nav|footer|aside|form|button)\b[^>]*>[\s\S]*?<\/\1>/gi, "");
  c = c.replace(/<[^>]*(class|id)=["'][^"']*(ad-|ads|advert|promo|subscribe|newsletter|paywall|cookie|modal|overlay)[^"']*["'][^>]*>[\s\S]*?<\/[^>]+>/gi, "");
  // remove inline scripts that survived
  c = c.replace(/<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>/gi, "");

  return c.trim();
}

/* =========================
 * CSS inlining (stylesheets + imports + url rewriting)
 * ========================= */

function pdf_fetchAndInlineCss_(headInner, baseUrl, opts) {
  let h = String(headInner || "");
  const cssLinks = [];

  // Match rel="stylesheet"
  const linkRe1 = /<link\b[^>]*rel=["']stylesheet["'][^>]*>/gi;
  // Match rel="preload" as="style" href="..." (common pattern)
  const linkRe2 = /<link\b[^>]*rel=["']preload["'][^>]*as=["']style["'][^>]*>/gi;

  const extractHref = (tag) => pdf_getAttr_(tag, "href");

  // Collect stylesheet links
  h.replace(linkRe1, (tag) => {
    const href = extractHref(tag);
    if (href) cssLinks.push(href);
    return tag;
  });

  h.replace(linkRe2, (tag) => {
    const href = extractHref(tag);
    if (href) cssLinks.push(href);
    return tag;
  });

  // Cap number of CSS files
  const maxFiles = opts.maxCssFiles || 3;
  const unique = [];
  cssLinks.forEach(u => { if (unique.indexOf(u) === -1) unique.push(u); });

  const chosen = unique.slice(0, maxFiles);

  let combined = "";
  for (let i = 0; i < chosen.length; i++) {
    const href = chosen[i];
    let abs;
    try { abs = new URL(href, baseUrl).href; } catch (e) { continue; }

    const cssTxt = pdf_fetchText_(abs, opts.maxCssBytes || 200000);
    if (!cssTxt) continue;

    let expanded = pdf_expandCssImports_(cssTxt, abs, opts);
    expanded = pdf_rewriteCssUrlsToAbsolute_(expanded, abs);
    if (opts.inlineCssBgImages) expanded = pdf_inlineCssBackgroundImages_(expanded, abs, opts);

    // Prune irrelevant CSS rules to reduce bloat
    expanded = pdf_pruneCssForPdf_(expanded);

    combined += `\n/* inlined: ${abs} */\n` + expanded + "\n";
  }

  return combined;
}

/**
 * Strip CSS rules that are irrelevant or harmful for PDF rendering:
 * - @media screen-only blocks (we want print or all)
 * - @keyframes / animations (don't work in PDF)
 * - @font-face with url() (can't load in PDF converter anyway)
 * - Overly long rules (>5000 chars, likely base64 data or minified junk)
 */
function pdf_pruneCssForPdf_(css) {
  var c = String(css);

  // Remove @media screen { ... } blocks (keep @media print and @media all)
  c = c.replace(/@media\s+screen\s*\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/gi, "");

  // Remove @keyframes blocks
  c = c.replace(/@keyframes\s+[^{]+\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/gi, "");
  c = c.replace(/@-webkit-keyframes\s+[^{]+\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/gi, "");

  // Remove animation properties
  c = c.replace(/animation[^:]*:[^;]+;/gi, "");
  c = c.replace(/transition[^:]*:[^;]+;/gi, "");

  // Remove @font-face blocks (PDF converter can't load external fonts)
  c = c.replace(/@font-face\s*\{[^}]*\}/gi, "");

  return c;
}

function pdf_fetchText_(url, maxChars) {
  try {
    const r = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { "User-Agent": PDF_USER_AGENT, "Accept": "text/css,*/*;q=0.8" }
    });
    const code = r.getResponseCode();
    if (code >= 400) return "";
    const txt = r.getContentText();
    if (!txt) return "";
    if (maxChars && txt.length > maxChars) return "";
    return txt;
  } catch (e) {
    return "";
  }
}

function pdf_expandCssImports_(cssText, cssBaseUrl, opts) {
  const maxImports = opts.maxCssImports || 2;
  let importsDone = 0;

  // @import "x";  or  @import url("x");
  const importRe = /@import\s+(?:url\()?["']([^"']+)["']\)?\s*;/gi;

  return String(cssText).replace(importRe, (m, importUrl) => {
    if (importsDone >= maxImports) return ""; // drop extra imports
    importsDone++;

    let abs;
    try { abs = new URL(importUrl, cssBaseUrl).href; } catch (e) { return ""; }
    const txt = pdf_fetchText_(abs, opts.maxCssBytes || 200000);
    if (!txt) return "";
    const expanded = pdf_rewriteCssUrlsToAbsolute_(txt, abs);
    return `\n/* inlined import: ${abs} */\n${expanded}\n`;
  });
}

function pdf_rewriteCssUrlsToAbsolute_(cssText, cssBaseUrl) {
  // Rewrite url(...) to absolute, but keep data: and about: and # anchors
  return String(cssText).replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/gi, (m, q, u) => {
    const raw = String(u || "").trim();
    if (!raw) return m;
    if (/^(data:|about:|#)/i.test(raw)) return m;
    try {
      const abs = new URL(raw, cssBaseUrl).href;
      return `url("${abs}")`;
    } catch (e) {
      return m;
    }
  });
}

function pdf_inlineCssBackgroundImages_(cssText, cssBaseUrl, opts) {
  const maxImgs = opts.maxCssBgImages || 8;
  const maxBytes = opts.maxCssBgImageBytes || 120000;
  let done = 0;

  return String(cssText).replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/gi, (m, q, u) => {
    if (done >= maxImgs) return m;

    const raw = String(u || "").trim();
    if (!raw) return m;
    if (/^(data:|about:|#)/i.test(raw)) return m;
    if (!/\.(png|jpg|jpeg|webp|gif|svg)(\?|#|$)/i.test(raw)) return m;

    let abs;
    try { abs = new URL(raw, cssBaseUrl).href; } catch (e) { return m; }

    const b = pdf_fetchBinary_(abs, maxBytes);
    if (!b || !b.bytes || !b.ct) return m;

    done++;
    const b64 = Utilities.base64Encode(b.bytes);
    return `url("data:${b.ct};base64,${b64}")`;
  });
}

function pdf_fetchBinary_(url, maxBytes) {
  try {
    const r = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { "User-Agent": PDF_USER_AGENT, "Accept": "image/*,*/*;q=0.8" }
    });
    const code = r.getResponseCode();
    if (code >= 400) return null;

    const headers = r.getHeaders();
    const ct = (headers["Content-Type"] || headers["content-type"] || "").toLowerCase();
    if (ct.indexOf("image/") !== 0 && ct.indexOf("font/") !== 0 && ct.indexOf("application/font") !== 0) return null;

    const bytes = r.getContent();
    if (maxBytes && bytes.length > maxBytes) return null;

    return { bytes: bytes, ct: ct };
  } catch (e) {
    return null;
  }
}

/* =========================
 * Inlining: HTML Images + inline style background images
 * ========================= */

function pdf_inlineImages_(html, baseUrl, opts) {
  let h = String(html);

  let count = 0;
  let totalBytes = 0;

  h = h.replace(/<img\b[^>]*>/gi, (tag) => {
    if (count >= (opts.maxImages || 10)) return tag;

    const candidates = pdf_collectImgCandidates_(tag);
    if (!candidates.length) return tag;

    // Try candidates from best → smaller until we find one that fits maxImageBytes and total cap
    let chosen = null;
    for (let i = 0; i < candidates.length; i++) {
      const src = candidates[i];
      if (!src || /^data:/i.test(src)) { chosen = src; break; }

      let abs;
      try { abs = new URL(src, baseUrl).href; } catch (e) { continue; }

      // Fetch without exceeding caps
      const b = pdf_fetchBinary_(abs, opts.maxImageBytes || 600000);
      if (!b || !b.bytes || !b.ct || b.ct.indexOf("image/") !== 0) {
        // If fetch failed, at least absolutize src
        continue;
      }

      if (opts.maxTotalInlineImageBytes && (totalBytes + b.bytes.length) > opts.maxTotalInlineImageBytes) {
        // total cap exceeded, stop inlining more
        break;
      }

      const b64 = Utilities.base64Encode(b.bytes);
      const dataUri = `data:${b.ct};base64,${b64}`;
      chosen = dataUri;
      totalBytes += b.bytes.length;
      break;
    }

    if (!chosen) {
      // no inline; just absolutize best candidate
      try {
        const abs = new URL(candidates[0], baseUrl).href;
        return pdf_setAttr_(tag, "src", abs);
      } catch (e) {
        return tag;
      }
    }

    count++;

    let newTag = pdf_setAttr_(tag, "src", chosen);
    // Drop srcset/sizes/lazy attrs after inlining
    newTag = newTag.replace(/\s(srcset|sizes|data-src|data-original|data-lazy-src|data-srcset|data-sizes)=["'][^"']*["']/gi, "");
    return newTag;
  });

  return h;
}

function pdf_collectImgCandidates_(imgTag) {
  const tag = String(imgTag);

  // 1) data-src / lazy variants
  const dataSrc = pdf_getAttr_(tag, "data-src") ||
                  pdf_getAttr_(tag, "data-lazy-src") ||
                  pdf_getAttr_(tag, "data-original");
  // 2) src
  const src = pdf_getAttr_(tag, "src");

  // 3) data-srcset / srcset
  const srcset = pdf_getAttr_(tag, "data-srcset") || pdf_getAttr_(tag, "srcset");

  const list = [];

  // Prefer srcset-based largest first (but keep src fallback)
  const fromSrcset = pdf_parseSrcset_(srcset);
  fromSrcset.forEach(u => { if (u) list.push(u); });

  if (dataSrc) list.push(dataSrc);
  if (src && src !== "#" && !/^about:blank/i.test(src)) list.push(src);

  // Deduplicate while preserving order
  const out = [];
  list.forEach(u => {
    const uu = String(u).trim();
    if (!uu) return;
    if (out.indexOf(uu) === -1) out.push(uu);
  });

  return out;
}

function pdf_parseSrcset_(srcset) {
  const s = String(srcset || "").trim();
  if (!s) return [];

  // Parse like: url1 320w, url2 640w, url3 1024w
  const parts = s.split(",").map(x => x.trim()).filter(Boolean);
  const items = parts.map(p => {
    const bits = p.split(/\s+/).filter(Boolean);
    const url = bits[0];
    let score = 0;
    const desc = bits[1] || "";
    const mW = desc.match(/^(\d+)w$/i);
    const mX = desc.match(/^(\d+(\.\d+)?)x$/i);
    if (mW) score = parseInt(mW[1], 10);
    else if (mX) score = Math.round(parseFloat(mX[1]) * 1000);
    return { url, score };
  });

  // Sort largest → smallest
  items.sort((a, b) => (b.score || 0) - (a.score || 0));

  return items.map(it => it.url);
}

function pdf_inlineStyleBackgroundImages_(html, baseUrl, opts) {
  // Inline background-image URLs in style="" attributes (small only)
  const maxBytes = opts.maxCssBgImageBytes || 120000;
  let done = 0;
  const maxImgs = opts.maxCssBgImages || 10;

  return String(html).replace(/\sstyle=["']([^"']*)["']/gi, (m, styleVal) => {
    if (done >= maxImgs) return m;
    let s = String(styleVal);

    s = s.replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/gi, (mm, q, u) => {
      if (done >= maxImgs) return mm;
      const raw = String(u || "").trim();
      if (!raw || /^(data:|about:|#)/i.test(raw)) return mm;
      if (!/\.(png|jpg|jpeg|webp|gif|svg)(\?|#|$)/i.test(raw)) return mm;

      let abs;
      try { abs = new URL(raw, baseUrl).href; } catch (e) { return mm; }

      const b = pdf_fetchBinary_(abs, maxBytes);
      if (!b || !b.bytes || !b.ct || b.ct.indexOf("image/") !== 0) return mm;

      done++;
      const b64 = Utilities.base64Encode(b.bytes);
      return `url("data:${b.ct};base64,${b64}")`;
    });

    return ` style="${pdf_escapeAttr_(s)}"`;
  });
}

/* =========================
 * Convert HTML → PDF
 * ========================= */

function pdf_htmlToPdfBlob_(html, pdfName) {
  const out = HtmlService.createHtmlOutput(html);
  return out.getAs(MimeType.PDF).setName(pdfName);
}

/* =========================
 * Small helpers
 * ========================= */

function pdf_getAttr_(tag, attr) {
  const re = new RegExp(`\\b${attr}\\s*=\\s*["']([^"']*)["']`, "i");
  const m = String(tag).match(re);
  return m ? m[1] : "";
}

function pdf_setAttr_(tag, attr, value) {
  const has = new RegExp(`\\b${attr}\\s*=`, "i").test(tag);
  if (has) {
    return String(tag).replace(
      new RegExp(`\\b${attr}\\s*=\\s*["'][^"']*["']`, "i"),
      `${attr}="${pdf_escapeAttr_(value)}"`
    );
  }
  return String(tag).replace(/>$/, ` ${attr}="${pdf_escapeAttr_(value)}">`);
}

function pdf_wordCount_(html) {
  const text = pdf_stripTags_(html).replace(/\s+/g, " ").trim();
  if (!text) return 0;
  return text.split(" ").length;
}

function pdf_stripTags_(s) {
  return String(s).replace(/<[^>]+>/g, " ");
}

function pdf_escapeAttr_(s) {
  return escapeHtml_(s).replace(/`/g, "&#96;");
}
