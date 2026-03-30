/*********************************
 * StorageRepo_Sheets.gs — All Sheets IO lives here (SAFE)
 * - Avoids ReferenceError if constants not defined
 * - Avoids auto-creating sheets on read paths (prevents web-app insert failures)
 * - Fixes RSS Feeds column mapping to A:Source B:URL C:Tags D:Notes E:Active
 *********************************/

// Sheet name getters — delegates to Config.gs constants
function repo_getRawSheetName_()     { return RAW_SHEET; }
function repo_getFeedsSheetName_()   { return FEEDS_SHEET; }
function repo_getControlSheetName_() { return CONTROL_SHEET; }
function repo_getRepoSheetAliases_() {
  var seen = {};
  var aliases = [];
  [REPO_SHEET, "Repository", "Article Repository"].forEach(function(name) {
    var clean = String(name || "").trim();
    if (!clean || seen[clean]) return;
    seen[clean] = true;
    aliases.push(clean);
  });
  return aliases;
}

// --- Sheet access helpers ---
function repo_getSheetOrThrow_(name) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(name);
  if (!sh) {
    const available = ss.getSheets().map(s => s.getName()).join(", ");
    throw new Error(`Sheet not found: "${name}". Available: ${available}`);
  }
  return sh;
}

function repo_getOrCreateSheet_(name) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

// --- RAW ARTICLES ---
function repo_resetRawArticles_() {
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());

  // Preserve carry-over articles across reset
  var carryOverRows = [];
  var lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    var totalCols = Math.max(8, sh.getLastColumn());
    var headers = sh.getRange(1, 1, 1, totalCols).getValues()[0];
    var hmap = headerMap_(headers);
    var coIdx = (hmap["carry over"] || hmap["carryover"] || 0) - 1;
    if (coIdx >= 0) {
      var data = sh.getRange(2, 1, lastRow - 1, totalCols).getValues();
      data.forEach(function(row) {
        var coVal = row[coIdx];
        if (coVal === true || coVal === 1 || String(coVal).trim().toLowerCase() === "true") {
          carryOverRows.push(row);
        }
      });
    }
  }

  sh.clearContents();
  repo_ensureRawArticlesHeader_(sh);

  // Re-append carry-over articles
  if (carryOverRows.length) {
    var cols = carryOverRows[0].length;
    sh.getRange(2, 1, carryOverRows.length, cols).setValues(carryOverRows);
  }

  return sh;
}

function repo_appendRawArticles_(rows) {
  if (!rows || !rows.length) return { count: 0, firstRow: -1 };
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  repo_ensureRawArticlesHeader_(sh);
  const firstRow = sh.getLastRow() + 1;
  // Pad rows to 8 columns (col H = Carry Over, default empty)
  const padded = rows.map(r => {
    var a = r.slice(0, 8);
    while (a.length < 8) a.push("");
    return a;
  });
  sh.getRange(firstRow, 1, padded.length, 8).setValues(padded);
  return { count: padded.length, firstRow: firstRow };
}

/**
 * After writing N rows starting at firstRow, overwrite with only the kept rows
 * and clear the leftover appended rows. Avoids row-shift work in large sheets.
 */
function repo_shrinkRawArticleRange_(firstRow, originalCount, keptRows) {
  if (originalCount <= 0 || keptRows.length >= originalCount) return;
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  if (keptRows.length > 0) {
    const paddedKept = keptRows.map(row => {
      const next = row.slice(0, 8);
      while (next.length < 8) next.push("");
      return next;
    });
    sh.getRange(firstRow, 1, paddedKept.length, 8).setValues(paddedKept);
  }
  var leftover = originalCount - keptRows.length;
  if (leftover > 0) {
    var clearRow = firstRow + keptRows.length;
    var clearCols = Math.max(8, sh.getLastColumn());
    sh.getRange(clearRow, 1, leftover, clearCols).clearContent();
  }
}

function repo_getRawArticleLinks_() {
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  repo_ensureRawArticlesHeader_(sh);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const values = sh.getRange(2, 2, lastRow - 1, 1).getValues();
  return values.map(row => row[0]).filter(Boolean);
}

function repo_pruneRawArticlesByAge_(maxAgeDays) {
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  repo_ensureRawArticlesHeader_(sh);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { removed: 0, kept: 0 };

  const days = Number(maxAgeDays);
  if (!days || days <= 0) return { removed: 0, kept: lastRow - 1 };

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - days);

  const totalCols = Math.max(8, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, totalCols).getValues()[0];
  const hmap = headerMap_(headers);
  const carryOverIdx = (hmap["carry over"] || hmap["carryover"] || 0) - 1;

  const data = sh.getRange(2, 1, lastRow - 1, totalCols).getValues();
  const kept = [];
  let removed = 0;

  data.forEach(row => {
    // Never prune carry-over articles
    if (carryOverIdx >= 0) {
      const coVal = row[carryOverIdx];
      if (coVal === true || coVal === 1 || String(coVal).trim().toLowerCase() === "true") {
        kept.push(row);
        return;
      }
    }

    const rawDate = row[2];
    let keep = true;
    if (rawDate) {
      const parsed = new Date(rawDate);
      if (!isNaN(parsed.getTime()) && parsed < cutoff) {
        keep = false;
      }
    }
    if (keep) {
      kept.push(row);
    } else {
      removed++;
    }
  });

  if (kept.length) {
    sh.getRange(2, 1, kept.length, totalCols).setValues(kept);
  }
  const clearStart = 2 + kept.length;
  if (clearStart <= lastRow) {
    sh.getRange(clearStart, 1, lastRow - clearStart + 1, totalCols).clearContent();
  }

  return { removed: removed, kept: kept.length };
}

function repo_ensureRawArticlesHeader_(sh) {
  const lastRow = sh.getLastRow();
  if (lastRow >= 1) return;
  sh.appendRow([
    "Title", "Link", "Date", "Source",
    "Theme", "Point of Interest",
    "Matching Keywords", "Carry Over"
  ]);
}

// --- RSS FEEDS (A:Source B:URL C:Tags D:Notes E:Active) ---
function repo_getActiveFeeds_() {
  const sh = repo_getSheetOrThrow_(repo_getFeedsSheetName_());
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const columnMap = repo_getFeedsColumnMap_(sh);
  const maxCol = repo_getFeedsMaxCol_(columnMap);
  const values = sh.getRange(2, 1, lastRow - 1, maxCol).getValues();

  return values
    .map(r => {
      const source = columnMap.source ? String(r[columnMap.source - 1] || "").trim() : "";
      const url    = columnMap.url ? String(r[columnMap.url - 1] || "").trim() : "";
      const tags   = columnMap.tags ? String(r[columnMap.tags - 1] || "").trim() : "";
      const notes  = columnMap.notes ? String(r[columnMap.notes - 1] || "").trim() : "";
      const activeRaw = columnMap.active ? r[columnMap.active - 1] : false;
      const active =
        activeRaw === true || activeRaw === 1 || String(activeRaw).trim().toLowerCase() === "true";

      return { url, active, sourceName: source, tags, notes };
    })
    .filter(x => x.active && x.url);
}

function repo_normalizeFeedHeader_(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/[^\w\s]/g, "")
    .replace(/\s+/g, " ");
}

function repo_getFeedsColumnMap_(sh) {
  const lastCol = Math.max(4, sh.getLastColumn());
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  const map = {};
  const labels = {
    source: ["source", "source name"],
    url: ["feed url", "url", "rss url"],
    tags: ["tags", "tag", "theme", "themes"],
    notes: ["notes", "note"],
    active: ["active", "enabled", "status"]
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

  if (!Object.keys(map).length) {
    return { source: 1, url: 2, tags: 3, notes: 4, active: 5 };
  }

  return map;
}

function repo_getFeedsMaxCol_(map) {
  const cols = Object.values(map).filter(Boolean);
  return cols.length ? Math.max(...cols) : 5;
}

// --- ARTICLE REPOSITORY ---
function repo_getRepoSheetName_() {
  var ss = getSpreadsheet_();
  var aliases = repo_getRepoSheetAliases_();
  for (var i = 0; i < aliases.length; i++) {
    if (ss.getSheetByName(aliases[i])) return aliases[i];
  }
  return REPO_SHEET;
}

var REPO_HEADER_ = [
  "Title", "Link", "Published Date", "Source", "Theme",
  "Point of Interest", "Section Title", "LLM Summary", "Relevance",
  "LLM Score", "Report Week", "Date Sent", "Tags", "Notes", "PDF File ID"
];

function repo_ensureRepoHeader_(sh) {
  if (sh.getLastRow() >= 1) return;
  sh.appendRow(REPO_HEADER_);
}

function repo_appendRepoArticles_(rows) {
  if (!rows || !rows.length) return { count: 0 };
  var sh = repo_getOrCreateSheet_(repo_getRepoSheetName_());
  repo_ensureRepoHeader_(sh);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, REPO_HEADER_.length).setValues(rows);
  return { count: rows.length };
}

function repo_getRepoArticleLinks_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(repo_getRepoSheetName_());
  if (!sh || sh.getLastRow() < 2) return new Set();
  var values = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
  var linkSet = new Set();
  values.forEach(function(r) {
    var link = normalizeLink_(r[0]);
    if (link) linkSet.add(link);
  });
  return linkSet;
}

/**
 * Strip basic HTML tags for plain-text storage in the sheet.
 */
function repo_stripHtml_(html) {
  return String(html || "")
    .replace(/<[^>]*>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&#\d+;/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Look up a topic's URL in Raw Articles to get theme, POI, score, date.
 */
function repo_enrichTopicFromRawSheet_(articleUrl) {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(repo_getRawSheetName_());
  if (!sh || sh.getLastRow() < 2) return {};

  var lastCol = Math.max(7, sh.getLastColumn());
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var hmap = headerMap_(headers);
  var data = sh.getRange(2, 1, sh.getLastRow() - 1, lastCol).getValues();

  var normUrl = normalizeLink_(articleUrl);
  var colLink = (hmap["link"] || hmap["url"] || 2) - 1;
  var colTheme = (hmap["theme"] || 5) - 1;
  var colPoi = (hmap["point of interest"] || hmap["poi"] || 6) - 1;
  var colDate = (hmap["date"] || 3) - 1;
  var colScore = (hmap["llm score"] || hmap["llm_score"] || 0) - 1;

  for (var i = 0; i < data.length; i++) {
    if (normalizeLink_(data[i][colLink]) === normUrl) {
      return {
        theme: String(data[i][colTheme] || "").trim(),
        poi: String(data[i][colPoi] || "").trim(),
        publishedDate: data[i][colDate] || "",
        llmScore: colScore >= 0 ? (Number(data[i][colScore]) || 0) : 0
      };
    }
  }
  return {};
}

/**
 * Get or create an archive subfolder inside a parent Drive folder.
 * We bucket by POI first because it is the more useful browsing level for the repo.
 */
function repo_getOrCreateArchiveFolder_(parentFolder, label) {
  var folderName = String(label || "").trim() || "Uncategorised";
  var iter = parentFolder.getFoldersByName(folderName);
  if (iter.hasNext()) return iter.next();
  return parentFolder.createFolder(folderName);
}

function repo_pickArchiveBucketLabel_(extra, topic, fallbackLabel) {
  var poi = String((extra && extra.poi) || (topic && topic.poi) || "").trim();
  if (poi) return poi;

  var sectionTitle = String((topic && topic.sectionTitle) || "").trim();
  if (sectionTitle) return sectionTitle;

  var theme = String((extra && extra.theme) || (topic && topic.theme) || "").trim();
  if (theme) return theme;

  return String(fallbackLabel || "").trim() || "Uncategorised";
}

function repo_buildArchivePdfName_(title, publicationName, preferredFilename) {
  var preferred = String(preferredFilename || "").trim();
  if (preferred) {
    var safePreferred = safeFilename_(preferred, "Article.pdf");
    return /\.pdf$/i.test(safePreferred) ? safePreferred : (safePreferred + ".pdf");
  }

  var formatted = String(title || "").trim() || "Article";
  if (typeof email_titleWithPublication_ === "function") {
    formatted = email_titleWithPublication_(formatted, publicationName || "");
  } else if (publicationName) {
    formatted = formatted + " - " + publicationName;
  }

  return safeFilename_(formatted, "Article") + ".pdf";
}

function repo_getAttachmentName_(att) {
  if (!att) return "";
  if (att.getName) {
    try {
      return String(att.getName() || "").trim();
    } catch (e) {}
  }
  return String(att.filename || att.name || "").trim();
}

function repo_getAttachmentBlob_(att) {
  if (!att) return null;
  if (att.getBlob) {
    try {
      return att.getBlob();
    } catch (e) {}
  }
  if (att.blob) return att.blob;
  return att;
}

function repo_findTopicAttachment_(attachments, topicNo) {
  if (!attachments || !attachments.length) return null;
  var targetNo = Number(topicNo || 0);
  if (!targetNo) return null;

  for (var i = 0; i < attachments.length; i++) {
    var attName = repo_getAttachmentName_(attachments[i]);
    var match = attName.match(/Article\s+(\d+)\b/i);
    if (match && Number(match[1]) === targetNo) return attachments[i];
  }

  return null;
}

/**
 * Save a PDF blob to the archive Drive folder, organized by POI/section.
 * Returns { fileId, fileUrl } or {} if no archive folder is configured.
 */
function repo_savePdfToArchive_(pdfBlob, title, bucketLabel, publishedDate, preferredFilename, publicationName) {
  var folderId = "";
  try {
    folderId = PropertiesService.getScriptProperties().getProperty("REPO_FOLDER_ID") || "";
  } catch (e) {}
  if (!folderId && typeof DEFAULT_REPO_FOLDER_ID !== "undefined") {
    folderId = String(DEFAULT_REPO_FOLDER_ID || "").trim();
  }
  folderId = normalizeDriveId_(folderId);
  if (!folderId) return {};

  try {
    var parentFolder = DriveApp.getFolderById(folderId);
    var archiveFolder = repo_getOrCreateArchiveFolder_(parentFolder, bucketLabel);
    var pdfName = repo_buildArchivePdfName_(title, publicationName, preferredFilename);

    var file = archiveFolder.createFile(pdfBlob.setName(pdfName));
    return { fileId: file.getId(), fileUrl: file.getUrl() };
  } catch (e) {
    Logger.log("repo_savePdfToArchive_ error: " + e);
    return {};
  }
}

/**
 * Main archival function — called after email generation.
 * topics: array from rpt_buildTopicsFromLinks_()
 * weekLabel: string like "03 Mar 2026"
 * attachments: optional array of {blob, name} from email package
 */
function repo_archiveTopicsToRepo_(topics, weekLabel, attachments) {
  if (!topics || !topics.length) return { archived: 0 };

  var existingLinks = repo_getRepoArticleLinks_();
  var now = new Date();
  var newRows = [];
  var archived = 0;
  var pdfSaved = 0;

  for (var i = 0; i < topics.length; i++) {
    var t = topics[i];
    var url = String(t.articleUrl || "").trim();
    if (!url) continue;

    var normUrl = normalizeLink_(url);
    if (existingLinks.has(normUrl)) continue;

    // Enrich from Raw Articles
    var extra = repo_enrichTopicFromRawSheet_(url);

    // Save PDF to Drive if available
    var pdfFileId = "";
    if (attachments && attachments.length) {
      var att = repo_findTopicAttachment_(attachments, i + 1);
      if (!att && attachments.length === topics.length) {
        att = attachments[i] || null;
      }
      if (att) {
        var blob = repo_getAttachmentBlob_(att);
        var bucketLabel = repo_pickArchiveBucketLabel_(extra, t);
        var publicationName = String(t.sourceName || "").trim();
        var preferredFilename = repo_getAttachmentName_(att);
        if (blob) {
          var saved = repo_savePdfToArchive_(
            blob,
            t.title || "Article",
            bucketLabel,
            extra.publishedDate,
            preferredFilename,
            publicationName
          );
          pdfFileId = saved.fileId || "";
          if (pdfFileId) pdfSaved++;
        }
      }
    }

    newRows.push([
      String(t.title || "").trim(),                           // A: Title
      url,                                                     // B: Link
      extra.publishedDate || "",                               // C: Published Date
      String(t.sourceName || "").trim(),                       // D: Source
      extra.theme || "",                                       // E: Theme
      extra.poi || "",                                         // F: Point of Interest
      String(t.sectionTitle || "").trim(),                     // G: Section Title
      repo_stripHtml_(t.summaryHtml || ""),                    // H: LLM Summary
      repo_stripHtml_(t.relevance20 || ""),                    // I: Relevance
      extra.llmScore || 0,                                     // J: LLM Score
      weekLabel || "",                                         // K: Report Week
      now,                                                     // L: Date Sent
      "",                                                      // M: Tags
      "",                                                      // N: Notes
      pdfFileId                                                // O: PDF File ID
    ]);

    existingLinks.add(normUrl);
    archived++;
  }

  if (newRows.length) {
    repo_appendRepoArticles_(newRows);
  }

  return { archived: archived, pdfSaved: pdfSaved };
}

// --- THEME RULES (A:Theme B:POI C:Keywords D:Active E:Exclude Keywords) ---
function repo_getActiveThemeRules_() {
  const sh = repo_getSheetOrThrow_(repo_getControlSheetName_());
  const lastRow = sh.getLastRow();

  const startRow =
    (typeof THEME_RULES_START_ROW !== "undefined" && Number(THEME_RULES_START_ROW) >= 1)
      ? Number(THEME_RULES_START_ROW)
      : 5;

  if (lastRow < startRow) return [];

  // Read 5 columns (E = Exclude Keywords; safe even if sheet has only 4 cols)
  const numCols = Math.max(5, sh.getLastColumn());
  const rows = sh.getRange(startRow, 1, lastRow - startRow + 1, Math.min(numCols, 5)).getValues();

  return rows
    .filter(r => {
      const theme = String(r[0] || "").trim();
      const keys  = String(r[2] || "").trim();
      const activeRaw = r[3];
      const isOn =
        activeRaw === true || activeRaw === 1 || String(activeRaw).trim().toLowerCase() === "true";

      // POI can be optional; don’t require it
      return isOn && theme && keys;
    })
    .map(r => {
      const theme = String(r[0] || "").trim();
      const poi   = String(r[1] || "").trim();

      const keywords = String(r[2] || "")
        .split(/[,;\n]+/g)
        .map(s => s.trim().toLowerCase())
        .filter(Boolean);

      // Build regexes only if helper exists
      const keywordRegexes = (typeof ingest_buildKeywordRegex_ === "function")
        ? keywords
            .map(k => ({ k, re: ingest_buildKeywordRegex_(k) }))
            .filter(x => x.re)
        : [];

      // Column E: Exclude / negative keywords (optional)
      const excludeRaw = String(r[4] || "").trim();
      const excludeKeywords = excludeRaw
        ? excludeRaw.split(/[,;\n]/g).map(s => s.trim().toLowerCase()).filter(Boolean)
        : [];

      const excludeRegexes = (typeof ingest_buildKeywordRegex_ === "function")
        ? excludeKeywords
            .map(k => ({ k, re: ingest_buildKeywordRegex_(k) }))
            .filter(x => x.re)
        : [];

      return { theme, poi, keywords, keywordRegexes, excludeKeywords, excludeRegexes };
    });
}
