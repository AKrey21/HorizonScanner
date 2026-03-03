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
  sh.clearContents();

  repo_ensureRawArticlesHeader_(sh);

  return sh;
}

function repo_appendRawArticles_(rows) {
  if (!rows || !rows.length) return { count: 0, firstRow: -1 };
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  repo_ensureRawArticlesHeader_(sh);
  const firstRow = sh.getLastRow() + 1;
  sh.getRange(firstRow, 1, rows.length, 7).setValues(rows);
  return { count: rows.length, firstRow: firstRow };
}

/**
 * After writing N rows starting at firstRow, overwrite with only the kept rows
 * and delete the leftover empty rows. Used after LLM pre-filter rejects some articles.
 */
function repo_shrinkRawArticleRange_(firstRow, originalCount, keptRows) {
  if (originalCount <= 0 || keptRows.length >= originalCount) return;
  const sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  if (keptRows.length > 0) {
    sh.getRange(firstRow, 1, keptRows.length, 7).setValues(keptRows);
  }
  var leftover = originalCount - keptRows.length;
  if (leftover > 0) {
    sh.deleteRows(firstRow + keptRows.length, leftover);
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

  const totalCols = Math.max(7, sh.getLastColumn());
  const data = sh.getRange(2, 1, lastRow - 1, totalCols).getValues();
  const kept = [];
  let removed = 0;

  data.forEach(row => {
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
    "Matching Keywords"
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
        .split(",")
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
