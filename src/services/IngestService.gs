/*********************************
 * IngestService.gs — Rules-only RSS ingest (SELF-CONTAINED, NO TDZ)
 * - Web-app safe (openById fallback)
 * - Includes repo_* functions + keyword regex builder
 *********************************/

/* ========= INGEST CONFIG =========
 * Reads from globals defined in Config.gs / UI.gs with sensible defaults.
 * Using a plain object instead of IIFE; globals are resolved at call time.
 */
var ING_CFG = {
  get CONTROL_SHEET()          { return (typeof CONTROL_SHEET !== "undefined") ? CONTROL_SHEET : "ThemeRules"; },
  get FEEDS_SHEET()            { return (typeof FEEDS_SHEET   !== "undefined") ? FEEDS_SHEET   : "RSS Feeds"; },
  get RAW_SHEET()              { return (typeof RAW_SHEET     !== "undefined") ? RAW_SHEET     : "Raw Articles"; },
  get THEME_RULES_START_ROW()  { return (typeof THEME_RULES_START_ROW !== "undefined") ? THEME_RULES_START_ROW : 5; },
  get INGEST_ALL_ARTICLES()    { return (typeof INGEST_ALL_ARTICLES !== "undefined") ? INGEST_ALL_ARTICLES : false; },
  get SPREADSHEET_ID()         { return (typeof SPREADSHEET_ID !== "undefined") ? SPREADSHEET_ID : ""; },
  // Tuning — override via top-level const if needed
  INGEST_FETCH_TIMEOUT_MS:  15000,
  INGEST_MAX_RUNTIME_MS:    180000,
  INGEST_CALL_BUDGET_MS:    180000,
  INGEST_STOP_NEW_WORK_MS:  160000,
  INGEST_FINAL_RESERVE_MS:  20000,
  INGEST_FETCH_BATCH_SIZE:  15,
  INGEST_DAILY_DAYS_BACK:   7,
  INGEST_PRUNE_DAYS:        7,
  INGEST_MAX_FEED_XML_CHARS: 1200000,
  INGEST_MAX_ENTRIES_PER_FEED: 80,
  // Article body enrichment — fetch full text for articles that didn't match keywords from RSS snippet alone
  INGEST_ENRICH_BORDERLINE:      true,
  INGEST_ENRICH_MAX_ARTICLES:    12,
  INGEST_ENRICH_MIN_BUDGET_MS:   35000,
  INGEST_ENRICH_FETCH_TIMEOUT_MS: 8000,
  // LLM relevance pre-filter — ask AI to gate-check matched articles before writing
  INGEST_LLM_PREFILTER:          true,
  INGEST_LLM_PREFILTER_BATCH:    10,
  INGEST_LLM_PREFILTER_PROMPT_CONCURRENCY: 3,
  INGEST_LLM_PREFILTER_MIN_BUDGET_MS: 25000
};

/* ========= UI ENDPOINTS ========= */

// Object endpoints (what your UI expects)
function ui_importRSS_7days_v2()  {
  var res = ingest_importRSS_(7, { maxRuntimeMs: ING_CFG.INGEST_MAX_RUNTIME_MS });
  res._sig = "IngestService.ui_importRSS_7days_v2 @ 2026-01-13";
  return res;
}
function ui_importRSS_14days_v1() {
  var saferBudget = Math.min(Number(ING_CFG.INGEST_MAX_RUNTIME_MS || 0) || 210000, 180000);
  var res = ingest_importRSS_(14, { maxRuntimeMs: saferBudget });
  res._sig = "IngestService.ui_importRSS_14days_v1 @ 2026-02-19";
  return res;
}
function ui_importRSS_daily_v1() {
  var res;
  try {
    res = ingest_dailyRawArticles_();
  } catch (err) {
    var msg = (err && err.message) ? err.message : String(err || "Unknown error");
    return { ok: false, message: msg, errors: [msg], _sig: "IngestService.ui_importRSS_daily_v1 @ 2026-01-13" };
  }
  if (!res || typeof res.ok === "undefined") {
    return {
      ok: false,
      message: "Daily ingest returned no response object.",
      errors: ["Daily ingest returned no response object."],
      _sig: "IngestService.ui_importRSS_daily_v1 @ 2026-01-13"
    };
  }
  res._sig = "IngestService.ui_importRSS_daily_v1 @ 2026-01-13";
  return res;
}
function ui_importRSS_30days_v2() {
  var res = ingest_importRSS_(30, { maxRuntimeMs: ING_CFG.INGEST_MAX_RUNTIME_MS });
  res._sig = "IngestService.ui_importRSS_30days_v2 @ 2026-02-19";
  return res;
}
function ui_importRSS_all_v2()    {
  var res = ingest_importRSS_(null, { maxRuntimeMs: ING_CFG.INGEST_MAX_RUNTIME_MS });
  res._sig = "IngestService.ui_importRSS_all_v2 @ 2026-01-13";
  return res;
}

function ui_importRSS_ping() {
  return { ok:true, _sig:"IngestService.ping @ 2026-01-13", now: new Date().toISOString() };
}

/* ========= INGEST PROGRESS REPORTING =========
 * Uses CacheService to publish live status updates during ingest.
 * The frontend polls ui_getIngestProgress_v1() to read them.
 */
var INGEST_PROGRESS_CACHE_KEY_ = "INGEST_PROGRESS_V1";
var INGEST_LLM_PREFILTER_RESPONSE_SCHEMA_ = {
  type: "object",
  properties: {
    results: {
      type: "array",
      items: {
        type: "object",
        properties: {
          n: { type: "number" },
          verdict: { type: "string" }
        },
        required: ["n", "verdict"]
      }
    }
  },
  required: ["results"]
};

function ingest_setProgress_(phase, detail) {
  try {
    var payload = JSON.stringify({
      phase: phase || "",
      detail: detail || "",
      ts: Date.now()
    });
    CacheService.getScriptCache().put(INGEST_PROGRESS_CACHE_KEY_, payload, 300);
  } catch (e) {
    // non-fatal — progress display is best-effort
  }
}

function ingest_clearProgress_() {
  try {
    CacheService.getScriptCache().remove(INGEST_PROGRESS_CACHE_KEY_);
  } catch (e) { /* ignore */ }
}

function ui_getIngestProgress_v1() {
  try {
    var raw = CacheService.getScriptCache().get(INGEST_PROGRESS_CACHE_KEY_);
    if (!raw) return { ok: true, phase: "", detail: "", ts: 0 };
    var obj = JSON.parse(raw);
    return { ok: true, phase: obj.phase || "", detail: obj.detail || "", ts: obj.ts || 0 };
  } catch (e) {
    return { ok: true, phase: "", detail: "", ts: 0 };
  }
}

/**
 * Daily ingest runner (intended for 12:00 daily trigger)
 * - Prunes raw articles older than INGEST_PRUNE_DAYS
 * - Appends new articles (no duplicates)
 */
function ingest_dailyRawArticles_() {
  var dailyImportBudgetMs = 240000;
  var pruneStats = repo_pruneRawArticlesByAge_(ING_CFG.INGEST_PRUNE_DAYS);
  pruneStats.maxAgeDays = ING_CFG.INGEST_PRUNE_DAYS;
  var ingestRes = ingest_importRSS_(ING_CFG.INGEST_DAILY_DAYS_BACK, {
    maxRuntimeMs: dailyImportBudgetMs
  });
  ingestRes.prune = pruneStats;

  if (ingestRes && ingestRes.ok && ingestRes.stats && Number(ingestRes.stats.imported || 0) > 0) {
    ingestRes.llm = ingest_runDailyLlmScoringForNewArticles_({ timeBudgetMs: 45000 });

    if (ingestRes.llm && ingestRes.llm.status === "in_progress") {
      ingestRes.llm.queue = ingest_scheduleDailyLlmScoring_();
    }

    if (ingestRes.llm && ingestRes.llm.ok === false) {
      if (!Array.isArray(ingestRes.errors)) ingestRes.errors = [];
      ingestRes.errors.push("Daily LLM scoring warning: " + String(ingestRes.llm.message || "Unknown LLM scoring error"));
    }
  } else {
    ingestRes.llm = {
      ok: true,
      status: "skipped",
      message: "No new articles imported; LLM scoring skipped."
    };
  }

  if (ingestRes && ingestRes.stats && ingestRes.stats.stoppedEarly) {
    ingestRes.message += " Daily ingest hit the time budget and stopped early; run again to continue from remaining feeds.";
  }

  ingestRes._sig = "IngestService.ingest_dailyRawArticles_ @ 2026-02-24";
  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty("RAW_INGEST_LAST_RUN", new Date().toISOString());
    props.setProperty("RAW_INGEST_LAST_STATUS", ingestRes.ok ? "ok" : "error");
    props.setProperty("RAW_INGEST_LAST_MESSAGE", String(ingestRes.message || ""));
    props.setProperty(
      "RAW_INGEST_LAST_RUNTIME_MS",
      String((ingestRes.stats && ingestRes.stats.runtimeMs) || "")
    );
    props.setProperty(
      "RAW_INGEST_LAST_STOPPED_EARLY",
      (ingestRes.stats && ingestRes.stats.stoppedEarly) ? "true" : "false"
    );
    props.setProperty(
      "RAW_INGEST_LAST_ERRORS",
      Array.isArray(ingestRes.errors) ? ingestRes.errors.slice(0, 3).join(" | ") : ""
    );
  } catch (e) {
    console.log("Failed to record RAW_INGEST_LAST_RUN:", e);
  }
  return ingestRes;
}

function ingest_scheduleDailyLlmScoring_() {
  var handlerName = "ingest_runDailyLlmScoringJob_";
  try {
    var triggers = ScriptApp.getProjectTriggers();
    var removed = 0;
    triggers.forEach(function (t) {
      if (t.getHandlerFunction && t.getHandlerFunction() === handlerName) {
        ScriptApp.deleteTrigger(t);
        removed += 1;
      }
    });

    ScriptApp.newTrigger(handlerName)
      .timeBased()
      .after(5000)
      .create();

    return {
      ok: true,
      status: "queued",
      handler: handlerName,
      replacedTriggers: removed,
      message: "Daily LLM scoring queued to run in background."
    };
  } catch (err) {
    return {
      ok: false,
      status: "queue_error",
      handler: handlerName,
      message: String(err && err.message ? err.message : err)
    };
  }
}

function ingest_runDailyLlmScoringJob_() {
  var handlerName = "ingest_runDailyLlmScoringJob_";
  var res = ingest_runDailyLlmScoringForNewArticles_({});

  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    if (t.getHandlerFunction && t.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(t);
    }
  });

  if (res && res.ok && res.status === "in_progress") {
    try {
      ScriptApp.newTrigger(handlerName)
        .timeBased()
        .after(15000)
        .create();
    } catch (e) {
      if (!Array.isArray(res.errors)) res.errors = [];
      res.errors.push("Failed to queue next LLM scoring pass: " + String(e && e.message ? e.message : e));
    }
  }

  return res;
}

function ingest_runDailyLlmScoringForNewArticles_(opts) {
  if (typeof ui_runRawArticlesLlmRank_v2 !== "function") {
    return { ok: false, message: "LLM scoring function ui_runRawArticlesLlmRank_v2 is unavailable." };
  }

  var prompt = (typeof RAW_LLM_GUIDE_TEXT !== "undefined" && RAW_LLM_GUIDE_TEXT)
    ? RAW_LLM_GUIDE_TEXT
    : "Score each article for executive horizon-scanning relevance and set publish_recommendation to publish, maybe, or skip.";

  var lastRes = ui_runRawArticlesLlmRank_v2({
    prompt: prompt,
    maxRows: 0,
    fetchText: false,
    sectorBy: "theme",
    timeBudgetMs: Number(opts && opts.timeBudgetMs || 0)
  });

  if (!lastRes || lastRes.ok !== true) {
    return {
      ok: false,
      message: (lastRes && lastRes.message) ? lastRes.message : "LLM scoring returned no response.",
      response: lastRes || null
    };
  }

  return {
    ok: true,
    status: lastRes.status || "done",
    meta: lastRes.meta || null,
    errors: Array.isArray(lastRes.errors) ? lastRes.errors : []
  };
}


function ui_freshSearchRawArticles_14days_v1() {
  var reset = repo_resetRawArticles_();
  var resetInfo = {
    sheetName: reset && reset.getName ? reset.getName() : ING_CFG.RAW_SHEET,
    rowsAfterReset: reset && reset.getLastRow ? reset.getLastRow() : 0
  };

  if (typeof ui_clearRawArticlesLlmRankCache_v1 === "function") {
    try {
      ui_clearRawArticlesLlmRankCache_v1();
    } catch (err) {
      // Non-fatal; we continue and let scoring rebuild cache.
    }
  }

  var ingestRes = ingest_importRSS_(7);
  ingestRes.reset = resetInfo;

  if (ingestRes && ingestRes.ok && ingestRes.stats && Number(ingestRes.stats.imported || 0) > 0) {
    ingestRes.llm = ingest_runDailyLlmScoringForNewArticles_({ timeBudgetMs: 45000 });

    if (ingestRes.llm && ingestRes.llm.status === "in_progress") {
      ingestRes.llm.queue = ingest_scheduleDailyLlmScoring_();
      ingestRes.llm.message = "LLM scoring started and queued to continue in background until all new rows are processed.";
    } else if (ingestRes.llm && ingestRes.llm.ok === true) {
      ingestRes.llm.message = "LLM scoring completed for newly imported articles.";
    }
  } else {
    ingestRes.llm = {
      ok: true,
      status: "skipped",
      message: "No new articles imported; LLM scoring skipped."
    };
  }

  ingestRes.message = "Fresh search complete: reset + import past 7 days.";
  ingestRes._sig = "IngestService.ui_freshSearchRawArticles_14days_v1 @ 2026-02-20";
  return ingestRes;
}

function ui_resetRawArticlesForFreshSearch_v1() {
  var reset = repo_resetRawArticles_();
  var resetInfo = {
    sheetName: reset && reset.getName ? reset.getName() : ING_CFG.RAW_SHEET,
    rowsAfterReset: reset && reset.getLastRow ? reset.getLastRow() : 0
  };

  if (typeof ui_clearRawArticlesLlmRankCache_v1 === "function") {
    try {
      ui_clearRawArticlesLlmRankCache_v1();
    } catch (err) {
      // non-fatal
    }
  }

  return {
    ok: true,
    message: "Raw Articles sheet reset and LLM cache cleared.",
    reset: resetInfo,
    _sig: "IngestService.ui_resetRawArticlesForFreshSearch_v1 @ 2026-02-20"
  };
}

function ui_runDailyLlmScoringForNewArticles_v1(payload) {
  var budget = Number(payload && payload.timeBudgetMs || 45000);
  if (!isFinite(budget) || budget < 10000) budget = 10000;

  var llm = ingest_runDailyLlmScoringForNewArticles_({ timeBudgetMs: budget });
  if (!llm || llm.ok !== true) {
    return {
      ok: false,
      message: (llm && llm.message) ? llm.message : "Failed to score newly imported articles.",
      llm: llm || null,
      _sig: "IngestService.ui_runDailyLlmScoringForNewArticles_v1 @ 2026-02-20"
    };
  }

  if (llm.status === "in_progress") {
    llm.queue = ingest_scheduleDailyLlmScoring_();
    llm.message = "LLM scoring started and queued to continue in background until all new rows are processed.";
  } else if (!llm.message) {
    llm.message = "LLM scoring completed for newly imported articles.";
  }

  return {
    ok: true,
    message: "LLM scoring run completed.",
    llm: llm,
    _sig: "IngestService.ui_runDailyLlmScoringForNewArticles_v1 @ 2026-02-20"
  };
}

function ui_rereadRescoreAllRawArticles_v1(payload) {
  if (typeof ui_clearRawArticlesLlmRankCache_v1 === "function") {
    ui_clearRawArticlesLlmRankCache_v1();
  }
  if (typeof raw_clearLlmRankProgress_ === "function") {
    raw_clearLlmRankProgress_();
  }

  var prompt = String((payload && payload.prompt) || "").trim();
  if (!prompt) {
    prompt = (typeof RAW_LLM_GUIDE_TEXT !== "undefined" && RAW_LLM_GUIDE_TEXT)
      ? RAW_LLM_GUIDE_TEXT
      : "Score each article for executive horizon-scanning relevance and set publish_recommendation to publish, maybe, or skip.";
  }

  var fetchText = true;
  if (payload && Object.prototype.hasOwnProperty.call(payload, "fetchText")) {
    fetchText = payload.fetchText !== false;
  }

  var llm = ui_runRawArticlesLlmRank_v2({
    prompt: prompt,
    maxRows: 0,
    fetchText: fetchText,
    onlyMissingLlm: true,
    sectorBy: "theme",
    timeBudgetMs: 45000
  });

  if (!llm || llm.ok !== true) {
    return {
      ok: false,
      message: llm && llm.message ? llm.message : "Failed to re-read and rescore all articles.",
      llm: llm || null,
      _sig: "IngestService.ui_rereadRescoreAllRawArticles_v1 @ 2026-02-20"
    };
  }

  if (llm.status === "in_progress") {
    llm.queue = ingest_scheduleDailyLlmScoring_();
  }

  return {
    ok: true,
    message: (fetchText ? "Re-read and rescore all articles started." : "Rescore all articles started (without re-read)."),
    llm: llm,
    _sig: "IngestService.ui_rereadRescoreAllRawArticles_v1 @ 2026-02-20"
  };
}

function ui_pruneRawArticlesNow_v1(payload) {
  var daysRaw = payload && payload.days;
  var days = Number(daysRaw || ING_CFG.INGEST_PRUNE_DAYS || 7);
  if (!isFinite(days) || days <= 0) days = ING_CFG.INGEST_PRUNE_DAYS || 7;
  days = Math.max(1, Math.round(days));

  var stats = repo_pruneRawArticlesByAge_(days);
  stats.maxAgeDays = days;
  return {
    ok: true,
    message: "Pruned Raw Articles older than " + days + " days.",
    prune: stats,
    _sig: "IngestService.ui_pruneRawArticlesNow_v1 @ 2026-02-19"
  };
}

/**
 * One-time helper to install a 12:00 daily trigger for ingest_dailyRawArticles_.
 */
function ingest_setupDailyRawIngestTrigger_() {
  var handlerName = "ingest_dailyRawArticles_";
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    if (t.getHandlerFunction && t.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyDays(1)
    .atHour(12)
    .create();
  return { ok: true, handler: handlerName, atHour: 12 };
}

/**
 * Ensures a daily trigger exists for ingest_dailyRawArticles_.
 * Safe to call on open; only creates a trigger if missing.
 */
function ingest_ensureDailyRawIngestTrigger_() {
  var handlerName = "ingest_dailyRawArticles_";
  var triggers = ScriptApp.getProjectTriggers();
  var existing = triggers.some(function (t) {
    return t.getHandlerFunction && t.getHandlerFunction() === handlerName;
  });
  if (existing) {
    return { ok: true, handler: handlerName, created: false };
  }
  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyDays(1)
    .atHour(12)
    .create();
  return { ok: true, handler: handlerName, created: true, atHour: 12 };
}

/* ========= MAIN INGEST ========= */

/**
 * Main ingest runner
 * Returns: { ok, message, stats, errors[], debug? }
 */
function ingest_importRSS_legacy_(daysBack, opts) {
  opts = opts || {};
  var t0 = Date.now();

  var stats = {
    daysBack: daysBack,
    feedsActive: 0,
    feedsProcessed: 0,
    feedErrors: 0,
    entriesSeen: 0,
    imported: 0,
    skippedDuplicate: 0,
    skippedDate: 0,
    skippedNoMatch: 0,
    skippedMissingFields: 0,
    skippedAiNoise: 0,
    enrichedAttempted: 0,
    enrichedRecovered: 0,
    llmPrefilterChecked: 0,
    llmPrefilterRemoved: 0,
    stoppedEarly: false,
    runtimeMs: 0
  };

  var errors = [];

  ingest_setProgress_("init", "Loading theme rules and feeds…");

  try {
    var themeRules = repo_getActiveThemeRules_();
    var feeds = repo_getActiveFeeds_();
    stats.feedsActive = feeds.length;

    var debug = {
      spreadsheetIdUsed: ING_CFG.SPREADSHEET_ID || "(active)",
      controlSheet: ING_CFG.CONTROL_SHEET,
      feedsSheet: ING_CFG.FEEDS_SHEET,
      rawSheet: ING_CFG.RAW_SHEET,
      themeRulesActive: Array.isArray(themeRules) ? themeRules.length : -1,
      feedsActive: Array.isArray(feeds) ? feeds.length : -1,
      firstFeed: feeds && feeds[0] ? (feeds[0].url || "") : "",
      ingestAll: ingest_shouldIngestAll_(),
      fetchTimeoutMs: ING_CFG.INGEST_FETCH_TIMEOUT_MS,
      maxRuntimeMs: ING_CFG.INGEST_MAX_RUNTIME_MS,
      fetchBatchSize: ING_CFG.INGEST_FETCH_BATCH_SIZE
    };

    if (!feeds.length) {
      stats.runtimeMs = Date.now() - t0;
      return { ok:false, message:'No active feeds found in "' + ING_CFG.FEEDS_SHEET + '".', stats:stats, errors:errors, debug:debug };
    }

    if (!themeRules.length && !ingest_shouldIngestAll_()) {
      stats.runtimeMs = Date.now() - t0;
      return { ok:false, message:'No active ThemeRules found in "' + ING_CFG.CONTROL_SHEET + '" (and INGEST_ALL_ARTICLES is false).', stats:stats, errors:errors, debug:debug };
    }

    var cutoff = null;
    if (daysBack !== null) {
      cutoff = new Date();
      cutoff.setDate(cutoff.getDate() - Number(daysBack));
    }

    var dedupSets = ingest_buildExistingDedupSets_();
    var seenLinks = dedupSets.links;
    var seenTitleKeys = dedupSets.titles;

    var allRowsToWrite = [];
    var pendingEnrich = [];   // articles with no keyword match — candidates for body-text enrichment
    var maxRuntimeMs = Number(opts.maxRuntimeMs || ING_CFG.INGEST_MAX_RUNTIME_MS || 0);
    var batchSize = Math.max(1, ING_CFG.INGEST_FETCH_BATCH_SIZE || 1);

    var totalBatches = Math.ceil(feeds.length / batchSize);

    for (var start = 0; start < feeds.length; start += batchSize) {
      if (maxRuntimeMs && (Date.now() - t0) > maxRuntimeMs) {
        stats.stoppedEarly = true;
        break;
      }

      var batchNum = Math.floor(start / batchSize) + 1;
      ingest_setProgress_("feeds", "Fetching feeds (batch " + batchNum + "/" + totalBatches + ")… " +
        stats.feedsProcessed + "/" + feeds.length + " processed, " + stats.imported + " matched so far");

      var batch = feeds.slice(start, start + batchSize).map(function (feedObj) {
        return {
          feedObj: feedObj,
          fixedUrl: ingest_fixGoogleNewsRssUrl_(feedObj.url)
        };
      });

      var fetchOptions = {
        muteHttpExceptions: true,
        followRedirects: true,
        timeout: ING_CFG.INGEST_FETCH_TIMEOUT_MS,
        headers: {
          "User-Agent": "Mozilla/5.0",
          "Accept": "application/rss+xml, application/xml;q=0.9, text/xml;q=0.8, */*;q=0.7"
        }
      };

      var requests = batch.map(function (item) {
        var req = {};
        Object.keys(fetchOptions).forEach(function (k) {
          req[k] = fetchOptions[k];
        });
        req.url = item.fixedUrl;
        return req;
      });

      var responses;
      try {
        responses = UrlFetchApp.fetchAll(requests);
      } catch (batchErr) {
        responses = batch.map(function (item) {
          try {
            return UrlFetchApp.fetch(item.fixedUrl, fetchOptions);
          } catch (singleErr) {
            return { __error: singleErr };
          }
        });
      }

      responses.forEach(function (response, idx) {
        var batchItem = batch[idx];
        var feedObj = batchItem.feedObj;
        var fixedUrl = batchItem.fixedUrl;
        stats.feedsProcessed++;

        if (response && response.__error) {
          stats.feedErrors++;
          errors.push("Feed error: " + fixedUrl + " → " + (response.__error.message || String(response.__error)));
          return;
        }

        try {
          var status = response.getResponseCode();
          if (status < 200 || status >= 300) {
            stats.feedErrors++;
            errors.push("Feed HTTP " + status + ": " + fixedUrl);
            return;
          }

          var xml = String(response.getContentText() || "").trim();
          if (!xml) {
             stats.feedErrors++;
             errors.push("Feed empty body: " + fixedUrl);
             return;
           }

          if (ING_CFG.INGEST_MAX_FEED_XML_CHARS && xml.length > Number(ING_CFG.INGEST_MAX_FEED_XML_CHARS)) {
            stats.feedErrors++;
            errors.push("Feed body too large (skipped): " + fixedUrl + " [chars=" + xml.length + "]");
            return;
          }


          var safeXml = xml.replace(/^\uFEFF/, "");
          var doc;
          try {
            doc = XmlService.parse(safeXml);
          } catch (parseErr) {
            stats.feedErrors++;
            errors.push("XML parse failed: " + fixedUrl);
            return;
          }

          var root = doc.getRootElement();
          var entries = ingest_getFeedEntries_(root);
          if (!entries.length) return;

          var maxEntries = Math.max(1, Number(ING_CFG.INGEST_MAX_ENTRIES_PER_FEED || 80));
          if (entries.length > maxEntries) entries = entries.slice(0, maxEntries);

          entries.forEach(function (entry) {
            stats.entriesSeen++;

            var title = ingest_getChildTextAny_(entry, ["title"]);
            var rawLink = ingest_getEntryLink_(entry);

            // Resolve Google News wrapper URLs to actual publisher URLs for dedup
            var resolvedLink = ingest_resolveGoogleNewsLink_(rawLink);
            var linkKey = normalizeLink_(resolvedLink);

            var pubDateText = ingest_getChildTextAny_(entry, [
              "pubDate",
              "published",
              "updated",
              "date",
              "created",
              "issued",
              "modified"
            ]);
            var desc = ingest_getChildTextAny_(entry, [
              "description",
              "summary",
              "content",
              "encoded"
            ]) || "";

            if (!title || !linkKey) {
              stats.skippedMissingFields++;
              return;
            }

            if (seenLinks.has(linkKey)) {
              stats.skippedDuplicate++;
              return;
            }
            seenLinks.add(linkKey);

            var pubDate = null;
            if (pubDateText) pubDate = new Date(pubDateText);

            if (cutoff) {
              if (pubDate && !isNaN(pubDate.getTime())) {
                if (pubDate < cutoff) {
                  stats.skippedDate++;
                  return;
                }
              }
            }

            var source =
              ingest_detectSourceFromEntry_(entry) ||
              feedObj.sourceName ||
              "Unknown";

            // Strip HTML tags and cap desc length to avoid false keyword hits
            // from full-article content in RSS <content>/<content:encoded> fields
            var cleanDesc = ingest_stripHtmlForMatching_(desc);
            if (cleanDesc.length > 600) cleanDesc = cleanDesc.slice(0, 600);
            var blob = (title + " " + cleanDesc).toLowerCase();

            var skipAiNoise = false;
            try {
              skipAiNoise = ingest_shouldSkipAiNoise_(feedObj.url, title, desc);
            } catch (aiNoiseErr) {
              skipAiNoise = false;
            }
            if (skipAiNoise) {
              stats.skippedAiNoise++;
              return;
            }

            var theme = "";
            var poi = "";
            var matchedKeywords = [];

            if (!ingest_shouldIngestAll_()) {
              var detected = ingest_detectFromRules_(blob, themeRules);
              theme = detected[0];
              poi = detected[1];
              matchedKeywords = detected[2];

              if (!theme) {
                // No match from RSS title+desc — queue for body-text enrichment if enabled
                if (ING_CFG.INGEST_ENRICH_BORDERLINE && pendingEnrich.length < (ING_CFG.INGEST_ENRICH_MAX_ARTICLES || 30)) {
                  pendingEnrich.push({
                    title: title, rawLink: resolvedLink, linkKey: linkKey,
                    pubDateText: pubDateText, source: source, desc: desc
                  });
                }
                stats.skippedNoMatch++;
                return;
              }
            }

            try {
              var titleKey = ingest_buildTitleDedupKey_(title);
              if (titleKey) {
                if (seenTitleKeys.has(titleKey)) {
                  stats.skippedDuplicate++;
                  return;
                }
                seenTitleKeys.add(titleKey);
              }
            } catch (titleDedupErr) {
              // non-fatal: keep ingest running even if title normalization fails
            }

            allRowsToWrite.push([
              title,
              resolvedLink,
              pubDateText,
              source,
              theme,
              poi,
              matchedKeywords.join(", ")
            ]);

            stats.imported++;
          });
        } catch (e) {
          stats.feedErrors++;
          errors.push("Feed error: " + fixedUrl + " → " + (e && e.message ? e.message : String(e)));
        }
      });
    }

    ingest_setProgress_("feeds_done", "Feeds loaded — " + stats.feedsProcessed + "/" + feeds.length +
      " feeds processed, " + stats.entriesSeen + " entries seen, " + stats.imported + " matched");

    /* ── Phase 2: Enrich borderline articles by fetching full body text ── */
    if (pendingEnrich.length > 0 && ING_CFG.INGEST_ENRICH_BORDERLINE) {
      var budgetLeft = maxRuntimeMs ? maxRuntimeMs - (Date.now() - t0) : Infinity;
      var minBudget = Number(ING_CFG.INGEST_ENRICH_MIN_BUDGET_MS || 30000);
      if (budgetLeft > minBudget) {
        ingest_setProgress_("enrich", "Enriching " + pendingEnrich.length + " borderline articles (fetching full text)…");
        try {
          var enrichResult = ingest_enrichBorderlineArticles_(pendingEnrich, themeRules, seenTitleKeys, t0, maxRuntimeMs);
          if (enrichResult.rows.length) {
            allRowsToWrite = allRowsToWrite.concat(enrichResult.rows);
            stats.imported += enrichResult.rows.length;
            stats.skippedNoMatch -= enrichResult.rows.length;
          }
          stats.enrichedAttempted = enrichResult.attempted;
          stats.enrichedRecovered = enrichResult.rows.length;
          if (enrichResult.errors.length) {
            errors = errors.concat(enrichResult.errors.slice(0, 10));
          }
        } catch (enrichErr) {
          errors.push("Enrichment phase error: " + (enrichErr && enrichErr.message ? enrichErr.message : String(enrichErr)));
        }
      }
    }

    /* ── Write articles to sheet first (data safe before LLM phase) ── */
    ingest_setProgress_("write", "Writing " + allRowsToWrite.length + " articles to sheet…");
    var writeResult = { count: 0, firstRow: -1 };
    if (allRowsToWrite.length) {
      writeResult = repo_appendRawArticles_(allRowsToWrite);
    }

    /* ── Phase 3: LLM relevance pre-filter (runs after write; deletes rejected rows) ── */
    if (allRowsToWrite.length > 0 && ING_CFG.INGEST_LLM_PREFILTER) {
      ingest_setProgress_("llm_filter", "AI relevance pre-filter — scanning " + allRowsToWrite.length + " articles…");
      try {
        var filterResult = ingest_llmPrefilterArticles_(allRowsToWrite, t0, maxRuntimeMs);
        stats.llmPrefilterChecked = filterResult.checked;
        stats.llmPrefilterRemoved = filterResult.removed;
        if (filterResult.removed > 0 && writeResult.firstRow > 0) {
          repo_shrinkRawArticleRange_(writeResult.firstRow, writeResult.count, filterResult.filtered);
          stats.imported -= filterResult.removed;
        }
        if (filterResult.errors.length) {
          errors = errors.concat(filterResult.errors.slice(0, 5));
        }
      } catch (llmErr) {
        errors.push("LLM pre-filter error: " + (llmErr && llmErr.message ? llmErr.message : String(llmErr)));
      }
    }

    var ms = Date.now() - t0;
    stats.runtimeMs = ms;
    ingest_setProgress_("done", "Import complete — " + stats.imported + " articles from " +
      stats.feedsProcessed + "/" + stats.feedsActive + " feeds (" + Math.round(ms / 1000) + "s)");
    return {
      ok: true,
      message: "RSS import complete: imported " + stats.imported + " articles from " +
        stats.feedsProcessed + "/" + stats.feedsActive + " active feeds in " + ms + "ms." +
        (stats.enrichedRecovered ? " (" + stats.enrichedRecovered + " recovered via body-text enrichment.)" : "") +
        (stats.llmPrefilterRemoved ? " (" + stats.llmPrefilterRemoved + " removed by LLM relevance filter.)" : "") +
        (stats.stoppedEarly ? " (Stopped early to avoid execution time limit.)" : ""),
      stats: stats,
      errors: errors.slice(0, 50),
      debug: debug
    };

  } catch (err) {
    stats.runtimeMs = Date.now() - t0;
    ingest_setProgress_("error", (err && err.message) ? err.message : String(err));
    return {
      ok: false,
      message: (err && err.message) ? err.message : String(err),
      stats: stats,
      errors: errors.slice(0, 50),
      debug: { where: "top-level catch", _err: String(err) }
    };
  }
}

function ingest_timeRemainingMs_(t0, maxRuntimeMs) {
  if (!maxRuntimeMs) return Infinity;
  return Math.max(0, Number(maxRuntimeMs) - (Date.now() - Number(t0 || 0)));
}

function ingest_prioritizeEnrichmentCandidates_(candidates, limit) {
  var list = Array.isArray(candidates) ? candidates.slice() : [];
  list.sort(function (a, b) {
    var dateDiff = Number(b && b.pubDateMs || 0) - Number(a && a.pubDateMs || 0);
    if (dateDiff !== 0) return dateDiff;

    var descDiff = Number(b && b.cleanDescLen || 0) - Number(a && a.cleanDescLen || 0);
    if (descDiff !== 0) return descDiff;

    var sourceDiff = Number(!!(b && b.sourceKnown)) - Number(!!(a && a.sourceKnown));
    if (sourceDiff !== 0) return sourceDiff;

    return String((a && a.title) || "").localeCompare(String((b && b.title) || ""));
  });

  var maxItems = Math.max(0, Number(limit || 0));
  return maxItems > 0 ? list.slice(0, maxItems) : list;
}

function ingest_importRSS_(daysBack, opts) {
  opts = opts || {};
  var t0 = Date.now();
  var phaseMs = {
    loadInputs: 0,
    fetchFeeds: 0,
    parseMatch: 0,
    enrich: 0,
    write: 0,
    llmPrefilter: 0,
    total: 0
  };

  var stats = {
    daysBack: daysBack,
    feedsActive: 0,
    feedsProcessed: 0,
    feedErrors: 0,
    entriesSeen: 0,
    imported: 0,
    skippedDuplicate: 0,
    skippedDate: 0,
    skippedNoMatch: 0,
    skippedMissingFields: 0,
    skippedAiNoise: 0,
    enrichedAttempted: 0,
    enrichedRecovered: 0,
    llmPrefilterChecked: 0,
    llmPrefilterRemoved: 0,
    stoppedEarly: false,
    stoppedEarlyReason: "",
    runtimeMs: 0,
    phaseMs: phaseMs
  };

  var errors = [];

  ingest_setProgress_("init", "Loading theme rules and feedsâ€¦");

  try {
    var loadStartedAt = Date.now();
    var requestedMaxRuntimeMs = Number(opts.maxRuntimeMs || ING_CFG.INGEST_MAX_RUNTIME_MS || 0);
    var callBudgetMs = Number(ING_CFG.INGEST_CALL_BUDGET_MS || ING_CFG.INGEST_MAX_RUNTIME_MS || 180000);
    var maxRuntimeMs = requestedMaxRuntimeMs > 0 ? Math.min(requestedMaxRuntimeMs, callBudgetMs) : callBudgetMs;
    var finalReserveMs = Math.max(5000, Number(ING_CFG.INGEST_FINAL_RESERVE_MS || 20000));
    var stopNewWorkAtMs = Math.min(
      Math.max(10000, maxRuntimeMs - finalReserveMs),
      Math.max(10000, Number(ING_CFG.INGEST_STOP_NEW_WORK_MS || 160000))
    );

    var themeRules = repo_getActiveThemeRules_();
    var feeds = repo_getActiveFeeds_();
    stats.feedsActive = feeds.length;

    var debug = {
      spreadsheetIdUsed: ING_CFG.SPREADSHEET_ID || "(active)",
      controlSheet: ING_CFG.CONTROL_SHEET,
      feedsSheet: ING_CFG.FEEDS_SHEET,
      rawSheet: ING_CFG.RAW_SHEET,
      themeRulesActive: Array.isArray(themeRules) ? themeRules.length : -1,
      feedsActive: Array.isArray(feeds) ? feeds.length : -1,
      firstFeed: feeds && feeds[0] ? (feeds[0].url || "") : "",
      ingestAll: ingest_shouldIngestAll_(),
      fetchTimeoutMs: ING_CFG.INGEST_FETCH_TIMEOUT_MS,
      maxRuntimeMs: ING_CFG.INGEST_MAX_RUNTIME_MS,
      requestedMaxRuntimeMs: requestedMaxRuntimeMs,
      effectiveMaxRuntimeMs: maxRuntimeMs,
      stopNewWorkAtMs: stopNewWorkAtMs,
      finalReserveMs: finalReserveMs,
      fetchBatchSize: ING_CFG.INGEST_FETCH_BATCH_SIZE
    };

    if (!feeds.length) {
      phaseMs.loadInputs = Date.now() - loadStartedAt;
      phaseMs.total = Date.now() - t0;
      stats.runtimeMs = phaseMs.total;
      return { ok:false, message:'No active feeds found in "' + ING_CFG.FEEDS_SHEET + '".', stats:stats, errors:errors, debug:debug };
    }

    if (!themeRules.length && !ingest_shouldIngestAll_()) {
      phaseMs.loadInputs = Date.now() - loadStartedAt;
      phaseMs.total = Date.now() - t0;
      stats.runtimeMs = phaseMs.total;
      return { ok:false, message:'No active ThemeRules found in "' + ING_CFG.CONTROL_SHEET + '" (and INGEST_ALL_ARTICLES is false).', stats:stats, errors:errors, debug:debug };
    }

    var cutoff = null;
    if (daysBack !== null) {
      cutoff = new Date();
      cutoff.setDate(cutoff.getDate() - Number(daysBack));
    }

    var dedupSets = ingest_buildExistingDedupSets_();
    var seenLinks = dedupSets.links;
    var seenTitleKeys = dedupSets.titles;
    var allRowsToWrite = [];
    var pendingEnrich = [];
    var batchSize = Math.max(1, ING_CFG.INGEST_FETCH_BATCH_SIZE || 1);

    phaseMs.loadInputs = Date.now() - loadStartedAt;

    var totalBatches = Math.ceil(feeds.length / batchSize);
    for (var start = 0; start < feeds.length; start += batchSize) {
      if (maxRuntimeMs && (Date.now() - t0) > stopNewWorkAtMs) {
        stats.stoppedEarly = true;
        stats.stoppedEarlyReason = "feed_fetch_budget";
        break;
      }

      var batchNum = Math.floor(start / batchSize) + 1;
      ingest_setProgress_("feeds", "Fetching feeds (batch " + batchNum + "/" + totalBatches + ")â€¦ " +
        stats.feedsProcessed + "/" + feeds.length + " processed, " + stats.imported + " matched so far");

      var batch = feeds.slice(start, start + batchSize).map(function (feedObj) {
        return {
          feedObj: feedObj,
          fixedUrl: ingest_fixGoogleNewsRssUrl_(feedObj.url)
        };
      });

      var fetchOptions = {
        muteHttpExceptions: true,
        followRedirects: true,
        timeout: ING_CFG.INGEST_FETCH_TIMEOUT_MS,
        headers: {
          "User-Agent": "Mozilla/5.0",
          "Accept": "application/rss+xml, application/xml;q=0.9, text/xml;q=0.8, */*;q=0.7"
        }
      };

      var requests = batch.map(function (item) {
        var req = {};
        Object.keys(fetchOptions).forEach(function (k) {
          req[k] = fetchOptions[k];
        });
        req.url = item.fixedUrl;
        return req;
      });

      var responses;
      var fetchStartedAt = Date.now();
      try {
        responses = UrlFetchApp.fetchAll(requests);
      } catch (batchErr) {
        responses = batch.map(function (item) {
          try {
            return UrlFetchApp.fetch(item.fixedUrl, fetchOptions);
          } catch (singleErr) {
            return { __error: singleErr };
          }
        });
      }
      phaseMs.fetchFeeds += Date.now() - fetchStartedAt;

      var parseStartedAt = Date.now();
      responses.forEach(function (response, idx) {
        var batchItem = batch[idx];
        var feedObj = batchItem.feedObj;
        var fixedUrl = batchItem.fixedUrl;
        stats.feedsProcessed++;

        if (response && response.__error) {
          stats.feedErrors++;
          errors.push("Feed error: " + fixedUrl + " â†’ " + (response.__error.message || String(response.__error)));
          return;
        }

        try {
          var status = response.getResponseCode();
          if (status < 200 || status >= 300) {
            stats.feedErrors++;
            errors.push("Feed HTTP " + status + ": " + fixedUrl);
            return;
          }

          var xml = String(response.getContentText() || "").trim();
          if (!xml) {
            stats.feedErrors++;
            errors.push("Feed empty body: " + fixedUrl);
            return;
          }

          if (ING_CFG.INGEST_MAX_FEED_XML_CHARS && xml.length > Number(ING_CFG.INGEST_MAX_FEED_XML_CHARS)) {
            stats.feedErrors++;
            errors.push("Feed body too large (skipped): " + fixedUrl + " [chars=" + xml.length + "]");
            return;
          }

          var safeXml = xml.replace(/^\uFEFF/, "");
          var doc;
          try {
            doc = XmlService.parse(safeXml);
          } catch (parseErr) {
            stats.feedErrors++;
            errors.push("XML parse failed: " + fixedUrl);
            return;
          }

          var root = doc.getRootElement();
          var entries = ingest_getFeedEntries_(root);
          if (!entries.length) return;

          var maxEntries = Math.max(1, Number(ING_CFG.INGEST_MAX_ENTRIES_PER_FEED || 80));
          if (entries.length > maxEntries) entries = entries.slice(0, maxEntries);

          entries.forEach(function (entry) {
            stats.entriesSeen++;

            var title = ingest_getChildTextAny_(entry, ["title"]);
            var rawLink = ingest_getEntryLink_(entry);
            var resolvedLink = ingest_resolveGoogleNewsLink_(rawLink);
            var linkKey = normalizeLink_(resolvedLink);

            var pubDateText = ingest_getChildTextAny_(entry, [
              "pubDate",
              "published",
              "updated",
              "date",
              "created",
              "issued",
              "modified"
            ]);
            var desc = ingest_getChildTextAny_(entry, [
              "description",
              "summary",
              "content",
              "encoded"
            ]) || "";

            if (!title || !linkKey) {
              stats.skippedMissingFields++;
              return;
            }

            if (seenLinks.has(linkKey)) {
              stats.skippedDuplicate++;
              return;
            }
            seenLinks.add(linkKey);

            var pubDate = null;
            if (pubDateText) pubDate = new Date(pubDateText);
            if (cutoff && pubDate && !isNaN(pubDate.getTime()) && pubDate < cutoff) {
              stats.skippedDate++;
              return;
            }

            var source =
              ingest_detectSourceFromEntry_(entry) ||
              feedObj.sourceName ||
              "Unknown";

            var cleanDesc = ingest_stripHtmlForMatching_(desc);
            if (cleanDesc.length > 600) cleanDesc = cleanDesc.slice(0, 600);
            var blob = (title + " " + cleanDesc).toLowerCase();

            var skipAiNoise = false;
            try {
              skipAiNoise = ingest_shouldSkipAiNoise_(feedObj.url, title, desc);
            } catch (aiNoiseErr) {
              skipAiNoise = false;
            }
            if (skipAiNoise) {
              stats.skippedAiNoise++;
              return;
            }

            var theme = "";
            var poi = "";
            var matchedKeywords = [];

            if (!ingest_shouldIngestAll_()) {
              var detected = ingest_detectFromRules_(blob, themeRules);
              theme = detected[0];
              poi = detected[1];
              matchedKeywords = detected[2];

              if (!theme) {
                if (ING_CFG.INGEST_ENRICH_BORDERLINE) {
                  pendingEnrich.push({
                    title: title,
                    rawLink: resolvedLink,
                    linkKey: linkKey,
                    pubDateText: pubDateText,
                    pubDateMs: (pubDate && !isNaN(pubDate.getTime())) ? pubDate.getTime() : 0,
                    source: source,
                    sourceKnown: !!(source && source !== "Unknown"),
                    desc: desc,
                    cleanDescLen: cleanDesc.length
                  });
                }
                stats.skippedNoMatch++;
                return;
              }
            }

            try {
              var titleKey = ingest_buildTitleDedupKey_(title);
              if (titleKey) {
                if (seenTitleKeys.has(titleKey)) {
                  stats.skippedDuplicate++;
                  return;
                }
                seenTitleKeys.add(titleKey);
              }
            } catch (titleDedupErr) {
              // Keep ingest running even if title normalization fails.
            }

            allRowsToWrite.push([
              title,
              resolvedLink,
              pubDateText,
              source,
              theme,
              poi,
              matchedKeywords.join(", ")
            ]);

            stats.imported++;
          });
        } catch (e) {
          stats.feedErrors++;
          errors.push("Feed error: " + fixedUrl + " â†’ " + (e && e.message ? e.message : String(e)));
        }
      });
      phaseMs.parseMatch += Date.now() - parseStartedAt;
    }

    ingest_setProgress_("feeds_done", "Feeds loaded â€” " + stats.feedsProcessed + "/" + feeds.length +
      " feeds processed, " + stats.entriesSeen + " entries seen, " + stats.imported + " matched");

    if (pendingEnrich.length > 0 && ING_CFG.INGEST_ENRICH_BORDERLINE) {
      var enrichBudgetLeft = ingest_timeRemainingMs_(t0, maxRuntimeMs);
      var enrichMinBudget = Number(ING_CFG.INGEST_ENRICH_MIN_BUDGET_MS || 35000);
      if (enrichBudgetLeft > enrichMinBudget) {
        var prioritizedEnrich = ingest_prioritizeEnrichmentCandidates_(
          pendingEnrich,
          Number(ING_CFG.INGEST_ENRICH_MAX_ARTICLES || 12)
        );
        ingest_setProgress_("enrich", "Enriching " + prioritizedEnrich.length + " of " + pendingEnrich.length + " borderline articlesâ€¦");
        var enrichStartedAt = Date.now();
        try {
          var enrichResult = ingest_enrichBorderlineArticles_(prioritizedEnrich, themeRules, seenTitleKeys, t0, maxRuntimeMs);
          if (enrichResult.rows.length) {
            allRowsToWrite = allRowsToWrite.concat(enrichResult.rows);
            stats.imported += enrichResult.rows.length;
            stats.skippedNoMatch -= enrichResult.rows.length;
          }
          stats.enrichedAttempted = enrichResult.attempted;
          stats.enrichedRecovered = enrichResult.rows.length;
          if (enrichResult.errors.length) {
            errors = errors.concat(enrichResult.errors.slice(0, 10));
          }
        } catch (enrichErr) {
          errors.push("Enrichment phase error: " + (enrichErr && enrichErr.message ? enrichErr.message : String(enrichErr)));
        } finally {
          phaseMs.enrich += Date.now() - enrichStartedAt;
        }
      }
    }

    ingest_setProgress_("write", "Writing " + allRowsToWrite.length + " articles to sheetâ€¦");
    var writeResult = { count: 0, firstRow: -1 };
    var writeStartedAt = Date.now();
    if (allRowsToWrite.length) {
      writeResult = repo_appendRawArticles_(allRowsToWrite);
    }
    phaseMs.write += Date.now() - writeStartedAt;

    if (allRowsToWrite.length > 0 && ING_CFG.INGEST_LLM_PREFILTER) {
      var llmBudgetLeft = ingest_timeRemainingMs_(t0, maxRuntimeMs);
      var llmMinBudget = Number(ING_CFG.INGEST_LLM_PREFILTER_MIN_BUDGET_MS || 25000);
      if (llmBudgetLeft > llmMinBudget) {
        ingest_setProgress_("llm_filter", "AI relevance pre-filter â€” scanning " + allRowsToWrite.length + " articlesâ€¦");
        var llmStartedAt = Date.now();
        try {
          var filterResult = ingest_llmPrefilterArticles_(allRowsToWrite, t0, maxRuntimeMs);
          stats.llmPrefilterChecked = filterResult.checked;
          stats.llmPrefilterRemoved = filterResult.removed;
          if (filterResult.removed > 0 && writeResult.firstRow > 0) {
            repo_shrinkRawArticleRange_(writeResult.firstRow, writeResult.count, filterResult.filtered);
            stats.imported = Math.max(0, stats.imported - filterResult.removed);
          }
          if (filterResult.errors.length) {
            errors = errors.concat(filterResult.errors.slice(0, 5));
          }
        } catch (llmErr) {
          errors.push("LLM pre-filter error: " + (llmErr && llmErr.message ? llmErr.message : String(llmErr)));
        } finally {
          phaseMs.llmPrefilter += Date.now() - llmStartedAt;
        }
      }
    }

    phaseMs.total = Date.now() - t0;
    stats.runtimeMs = phaseMs.total;
    ingest_setProgress_("done", "Import complete â€” " + stats.imported + " articles from " +
      stats.feedsProcessed + "/" + stats.feedsActive + " feeds (" + Math.round(phaseMs.total / 1000) + "s)");

    var stoppedEarlyMsg = "";
    if (stats.stoppedEarly) {
      stoppedEarlyMsg = (stats.stoppedEarlyReason === "feed_fetch_budget")
        ? " (Stopped early after feed fetch/parsing to stay within the GAS time budget.)"
        : " (Stopped early to stay within the GAS time budget.)";
    }

    return {
      ok: true,
      message: "RSS import complete: imported " + stats.imported + " articles from " +
        stats.feedsProcessed + "/" + stats.feedsActive + " active feeds in " + phaseMs.total + "ms." +
        (stats.enrichedRecovered ? " (" + stats.enrichedRecovered + " recovered via body-text enrichment.)" : "") +
        (stats.llmPrefilterRemoved ? " (" + stats.llmPrefilterRemoved + " removed by LLM relevance filter.)" : "") +
        stoppedEarlyMsg,
      stats: stats,
      errors: errors.slice(0, 50),
      debug: debug
    };

  } catch (err) {
    phaseMs.total = Date.now() - t0;
    stats.runtimeMs = phaseMs.total;
    ingest_setProgress_("error", (err && err.message) ? err.message : String(err));
    return {
      ok: false,
      message: (err && err.message) ? err.message : String(err),
      stats: stats,
      errors: errors.slice(0, 50),
      debug: { where: "top-level catch", _err: String(err) }
    };
  }
}

function ingest_buildExistingLinkSet_() {
  var links = repo_getRawArticleLinks_();
  var set = new Set();
  links.forEach(function (rawLink) {
    var linkKey = normalizeLink_(rawLink);
    if (linkKey) set.add(linkKey);
  });
  return set;
}

/**
 * Build both link and title dedup sets from existing Raw Articles.
 * Title set catches duplicates across runs when URLs differ
 * (e.g. Google News wrapper vs publisher URL).
 */
function ingest_buildExistingDedupSets_() {
  var sh = repo_getOrCreateSheet_(repo_getRawSheetName_());
  repo_ensureRawArticlesHeader_(sh);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return { links: new Set(), titles: new Set() };

  var values = sh.getRange(2, 1, lastRow - 1, 2).getValues(); // cols A (Title) and B (Link)
  var links = new Set();
  var titles = new Set();

  values.forEach(function (row) {
    var link = row[1];
    if (link) {
      var linkKey = normalizeLink_(String(link));
      if (linkKey) links.add(linkKey);
    }
    var title = row[0];
    if (title) {
      var titleKey = ingest_buildTitleDedupKey_(String(title));
      if (titleKey) titles.add(titleKey);
    }
  });

  return { links: links, titles: titles };
}

/**
 * Resolve a Google News wrapper URL to the actual publisher URL.
 * Tries fast base64 token decode first (no network), then falls back
 * to network-based resolution methods.
 * Returns the original URL if not a Google News wrapper or if resolution fails.
 */
/**
 * Resolve a Google News wrapper URL to the actual publisher URL.
 * During ingest we ONLY use the fast offline base64 decode to avoid
 * blowing the 6-min GAS execution budget on network calls.
 * Network-based resolution (batchexecute, redirect hops) is deferred
 * to report-time via resolveUrlIfGoogleNews_ in ReportLib.gs.
 */
function ingest_resolveGoogleNewsLink_(url) {
  if (!url) return url;
  var u = String(url).trim();

  // Quick check: only process Google News wrapper URLs
  if (typeof isGoogleNewsWrapper_ !== "function" || !isGoogleNewsWrapper_(u)) return u;

  // Fast offline only: base64 token decode (no network calls)
  try {
    if (typeof extractGoogleNewsToken_ === "function" && typeof decodeGoogleNewsTokenToUrl_ === "function") {
      var token = extractGoogleNewsToken_(u);
      if (token) {
        var decoded = decodeGoogleNewsTokenToUrl_(token);
        if (decoded && typeof isGoodResolvedPublisherUrl_ === "function" &&
            isGoodResolvedPublisherUrl_(decoded)) {
          return decoded;
        }
      }
    }
  } catch (e) {
    // fall through
  }

  // Network resolution skipped during ingest for performance.
  // Return original URL — will be resolved at report/display time.
  return u;
}

function ingest_buildTitleDedupKey_(title) {
  var raw = String(title || "").toLowerCase();
  if (!raw) return "";

  var cleaned = raw
    .replace(/&amp;/g, " and ")
    .replace(/[^a-z0-9\s]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!cleaned) return "";

  var stop = {
    the: 1, a: 1, an: 1, to: 1, for: 1, of: 1, on: 1, in: 1,
    with: 1, at: 1, by: 1, from: 1, how: 1, why: 1, what: 1,
    when: 1, where: 1
  };

  var parts = cleaned.split(" ");
  var kept = [];
  for (var i = 0; i < parts.length; i++) {
    var w = parts[i];
    if (!w || stop[w]) continue;
    kept.push(w);
    if (kept.length >= 24) break;
  }

  if (!kept.length) kept = parts.slice(0, 24);
  return kept.join(" ").slice(0, 180);
}


/* ========= KEYWORDS / MATCHING ========= */

function ingest_shouldIngestAll_() {
  return ING_CFG.INGEST_ALL_ARTICLES === true;
}

function ingest_parseKeywords_(s) {
  return String(s || "")
    .split(/[,;\n]/g)
    .map(function (x) { return String(x || "").trim().toLowerCase(); })
    .filter(function (x) { return !!x; });
}

/**
 * Match article text against theme rules using specificity-weighted scoring.
 *
 * Scoring formula per rule:
 *   hitCount       = number of keywords that matched
 *   hitRatio       = hitCount / totalKeywords  (0..1)
 *   specificityPct = hitRatio * 100
 *   score          = hitCount + specificityPct
 *
 * This means a rule that matches 2/3 keywords (score = 2 + 66.7 = 68.7)
 * beats a rule that matches 2/20 keywords (score = 2 + 10 = 12).
 * Broad catch-all themes with many generic keywords are penalised because
 * their hit-ratio is low, while focused rules with fewer, precise keywords
 * get a specificity bonus that pushes them ahead.
 */
function ingest_detectFromRules_(textLower, rules) {
  var matches = [];

  for (var i = 0; i < rules.length; i++) {
    var r = rules[i];

    // Check exclusion keywords first — if any match, skip this rule entirely
    var excludeRegs = r.excludeRegexes || [];
    var excluded = false;
    for (var e = 0; e < excludeRegs.length; e++) {
      if (excludeRegs[e].re.test(textLower)) {
        excluded = true;
        break;
      }
    }
    if (excluded) continue;

    var hitCount = 0;
    var hits = [];

    var regs = r.keywordRegexes || [];
    for (var j = 0; j < regs.length; j++) {
      var obj = regs[j];
      if (obj.re.test(textLower)) {
        hitCount++;
        hits.push(obj.k);
      }
    }

    if (hitCount < 1) continue;

    // Specificity-weighted score: raw hits + ratio bonus (0-100)
    var totalKeywords = regs.length || 1;
    var hitRatio = hitCount / totalKeywords;
    var score = hitCount + (hitRatio * 100);

    matches.push({ rule: r, score: score, hits: hits });
  }

  if (!matches.length) return [null, null, []];

  // Keep multiple rule matches so one article can carry multiple themes.
  // Sort by specificity score to keep output stable and most-relevant-first.
  matches.sort(function (a, b) { return b.score - a.score; });

  var themes = [];
  var pois = [];
  var keywordMap = {};

  matches.forEach(function (m) {
    var theme = String((m.rule && m.rule.theme) || "").trim();
    var poi = String((m.rule && m.rule.poi) || "").trim();
    if (theme && themes.indexOf(theme) === -1) themes.push(theme);
    if (poi && pois.indexOf(poi) === -1) pois.push(poi);

    (m.hits || []).forEach(function (k) {
      if (k) keywordMap[k] = true;
    });
  });

  var matchedKeywords = Object.keys(keywordMap);
  return [themes.join(" | "), pois.join(" | "), matchedKeywords];
}

/**
 * Strip HTML tags, script/style blocks, and HTML entities from a string.
 * Used to clean RSS description/content before keyword matching so that
 * HTML markup doesn't cause false keyword hits.
 */
function ingest_stripHtmlForMatching_(html) {
  if (!html) return "";
  return String(html)
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&[a-z0-9#]+;/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function ingest_escapeRegex_(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Keyword -> regex
 * Supports:
 * - phrases (space => \\s+)
 * - wildcard * (e.g. "layoff*" matches layoff, layoffs, layoff-related)
 */
function ingest_buildKeywordRegex_(kw) {
  var raw = String(kw || "").trim().toLowerCase();
  if (!raw) return null;

  var escaped = ingest_escapeRegex_(raw);
  escaped = escaped.replace(/\\\*/g, "[a-z0-9_-]*");

  var phrase = escaped.replace(/\s+/g, "\\s+");

  var isShortSingleToken = raw.length <= 3 && !/\s/.test(raw) && raw.indexOf("*") === -1;
  if (isShortSingleToken) {
    return new RegExp("(^|[^a-z0-9_])" + phrase + "([^a-z0-9_]|$)", "i");
  }

  var startsWithWord = /^[a-z0-9_]/i.test(raw);
  var endsWithWord   = /[a-z0-9_]$/i.test(raw);

  var left  = startsWithWord ? "\\b" : "";
  var right = endsWithWord ? "\\b" : "";

  return new RegExp(left + phrase + right, "i");
}

/* ========= ARTICLE BODY ENRICHMENT =========
 * Fetches full HTML for articles that didn't match any keyword from RSS title+desc,
 * re-runs keyword matching with the enriched body text, and returns newly qualifying articles.
 */
function ingest_enrichBorderlineArticles_(candidates, themeRules, seenTitleKeys, t0, maxRuntimeMs) {
  var result = { rows: [], attempted: 0, errors: [] };
  if (!candidates || !candidates.length) return result;

  var timeout = Number(ING_CFG.INGEST_ENRICH_FETCH_TIMEOUT_MS || 8000);
  var batchSize = 10; // fetch 10 URLs at a time

  for (var start = 0; start < candidates.length; start += batchSize) {
    // Check runtime budget
    if (maxRuntimeMs && (Date.now() - t0) > (maxRuntimeMs - Number(ING_CFG.INGEST_ENRICH_MIN_BUDGET_MS || 15000))) {
      break;
    }

    var batch = candidates.slice(start, start + batchSize);
    var requests = batch.map(function (c) {
      return {
        url: c.rawLink,
        muteHttpExceptions: true,
        followRedirects: true,
        timeout: timeout,
        headers: {
          "User-Agent": BROWSER_USER_AGENT,
          "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
        }
      };
    });

    var responses;
    try {
      responses = UrlFetchApp.fetchAll(requests);
    } catch (batchErr) {
      result.errors.push("Enrich batch fetch failed: " + (batchErr.message || String(batchErr)));
      continue;
    }

    responses.forEach(function (resp, idx) {
      var c = batch[idx];
      result.attempted++;

      try {
        var code = resp.getResponseCode();
        if (code < 200 || code >= 300) return;

        var html = String(resp.getContentText() || "");
        if (!html || html.length < 200) return;

        // Extract readable body text (reuse helper from articlefetch.gs)
        var bodyText = "";
        if (typeof extractReadableText_ === "function") {
          bodyText = extractReadableText_(html);
        } else {
          // Minimal fallback: strip tags
          bodyText = html.replace(/<script[\s\S]*?<\/script>/gi, " ")
            .replace(/<style[\s\S]*?<\/style>/gi, " ")
            .replace(/<[^>]+>/g, " ")
            .replace(/\s+/g, " ").trim();
          if (bodyText.length > 8000) bodyText = bodyText.slice(0, 8000);
        }

        if (!bodyText || bodyText.length < 50) return;

        // Re-run keyword matching with enriched text (clean desc, bodyText is already clean)
        var cleanEnrichDesc = ingest_stripHtmlForMatching_(c.desc || "");
        if (cleanEnrichDesc.length > 600) cleanEnrichDesc = cleanEnrichDesc.slice(0, 600);
        var enrichedBlob = (c.title + " " + cleanEnrichDesc + " " + bodyText).toLowerCase();
        var detected = ingest_detectFromRules_(enrichedBlob, themeRules);
        var theme = detected[0];
        var poi = detected[1];
        var matchedKeywords = detected[2];

        if (!theme) return;

        // Title dedup check
        try {
          var titleKey = ingest_buildTitleDedupKey_(c.title);
          if (titleKey && seenTitleKeys.has(titleKey)) return;
          if (titleKey) seenTitleKeys.add(titleKey);
        } catch (e) {}

        result.rows.push([
          c.title,
          c.rawLink,
          c.pubDateText,
          c.source,
          theme,
          poi,
          matchedKeywords.join(", ")
        ]);
      } catch (e) {
        // Non-fatal: skip this article
      }
    });
  }

  return result;
}

/* ========= LLM RELEVANCE PRE-FILTER =========
 * Sends matched articles to AI for a quick YES/NO relevance check.
 * Filters out articles where keyword match was coincidental (e.g. "training" in sports context).
 * Always starts (never skipped), but gracefully keeps remaining articles unfiltered
 * if the runtime budget runs low — prevents GAS 6-min timeout from losing all ingested data.
 */
function ingest_llmPrefilterArticles_legacy_(rows, t0, maxRuntimeMs) {
  var result = { filtered: rows, checked: 0, removed: 0, kept_unfiltered: 0, errors: [] };

  // Bail if AI functions are unavailable
  if (typeof aiGenerateText_ !== "function") {
    result.errors.push("aiGenerateText_ not available; skipping LLM pre-filter.");
    return result;
  }

  var batchSize = Math.max(5, Math.min(20, Number(ING_CFG.INGEST_LLM_PREFILTER_BATCH || 15)));
  var keep = [];
  // Data is already written to the sheet before this phase runs.
  // Reserve 5s for the post-filter row cleanup (shrink/delete).
  var safetyMarginMs = 5000;

  for (var start = 0; start < rows.length; start += batchSize) {
    // If running low on time, keep remaining articles unfiltered.
    // Data is already safe in the sheet — worst case is some unfiltered rows remain.
    if (maxRuntimeMs && t0 && (Date.now() - t0) > (maxRuntimeMs - safetyMarginMs)) {
      for (var r = start; r < rows.length; r++) keep.push(rows[r]);
      result.kept_unfiltered = rows.length - start;
      break;
    }

    var batch = rows.slice(start, start + batchSize);
    var promptLines = [
      "You are a relevance filter for a workforce/workplace horizon-scanning system",
      "for Singapore's Ministry of Manpower (MOM).",
      "",
      "For each numbered article, respond YES if it meaningfully relates to ANY of:",
      "- workforce, workplace, employment, or labour policy (any country)",
      "- skills development, training, reskilling (in a jobs/career context)",
      "- industrial relations, wages, hiring, layoffs",
      "- occupational safety & health",
      "- labour market trends, forecasts, or future of work",
      "- innovative thought leadership on work, organisations, or management",
      "- research or evidence on labour, employment, or workplace issues",
      "- new programmes, schemes, or policy experiments from any economy",
      "- comparative insights into how different countries handle work/employment",
      "",
      "Respond NO if:",
      "- the keyword match is clearly coincidental (e.g. 'training' about sports/pets,",
      "  'union' about a political union, 'platform' about a tech product, 'labour' about childbirth)",
      "- the article is primarily about Singapore domestic news, Singapore government policy,",
      "  or Singapore-specific events. This scanner seeks INTERNATIONAL/overseas articles that",
      "  Singapore could learn from — not coverage of Singapore itself.",
      "",
      "When in doubt about topic relevance, say YES. But be strict about excluding Singapore-focused articles.",
      "",
      "Articles:"
    ];

    batch.forEach(function (row, idx) {
      // row: [title, link, date, source, theme, poi, matchedKeywords]
      promptLines.push((idx + 1) + ". " + String(row[0] || "") + " [Keywords: " + String(row[6] || "") + "]");
    });

    promptLines.push("");
    promptLines.push("Respond ONLY as numbered lines like:");
    promptLines.push("1: YES");
    promptLines.push("2: NO");

    try {
      var response = aiGenerateText_(promptLines.join("\n"), {
        model: getAiModel_(getAiProvider_(), null),
        temperature: 0.1,
        maxOutputTokens: Math.max(100, batch.length * 10)
      });

      // Parse YES/NO responses
      var verdicts = {};
      var lines = String(response || "").split(/\n/);
      lines.forEach(function (line) {
        var m = line.match(/^\s*(\d+)\s*[:.\-]\s*(YES|NO)\s*$/i);
        if (m) {
          verdicts[Number(m[1])] = String(m[2]).toUpperCase();
        }
      });

      batch.forEach(function (row, idx) {
        var num = idx + 1;
        result.checked++;
        var verdict = verdicts[num];
        // Default to YES (keep) if LLM didn't return a clear answer
        if (verdict === "NO") {
          result.removed++;
        } else {
          keep.push(row);
        }
      });
    } catch (llmErr) {
      // On LLM error, keep all articles in this batch (fail open)
      result.errors.push("LLM pre-filter batch error: " + (llmErr.message || String(llmErr)));
      batch.forEach(function (row) { keep.push(row); });
    }
  }

  result.filtered = keep;
  return result;
}

function ingest_normalizeLlmPrefilterVerdict_(value) {
  var raw = String(value || "").trim().toUpperCase();
  if (!raw) return "";
  if (raw === "NO" || raw === "SKIP" || raw === "FALSE" || raw === "REJECT") return "NO";
  if (raw === "YES" || raw === "KEEP" || raw === "TRUE" || raw === "PASS") return "YES";
  return "";
}

function ingest_buildLlmPrefilterPrompt_(rows) {
  var promptLines = [
    "You are a relevance filter for a workforce/workplace horizon-scanning system",
    "for Singapore's Ministry of Manpower (MOM).",
    "",
    "For each numbered article, respond YES if it meaningfully relates to ANY of:",
    "- workforce, workplace, employment, or labour policy (any country)",
    "- skills development, training, reskilling (in a jobs/career context)",
    "- industrial relations, wages, hiring, layoffs",
    "- occupational safety & health",
    "- labour market trends, forecasts, or future of work",
    "- innovative thought leadership on work, organisations, or management",
    "- research or evidence on labour, employment, or workplace issues",
    "- new programmes, schemes, or policy experiments from any economy",
    "- comparative insights into how different countries handle work/employment",
    "",
    "Respond NO if:",
    "- the keyword match is clearly coincidental (e.g. 'training' about sports/pets,",
    "  'union' about a political union, 'platform' about a tech product, 'labour' about childbirth)",
    "- the article is primarily about Singapore domestic news, Singapore government policy,",
    "  or Singapore-specific events. This scanner seeks INTERNATIONAL/overseas articles that",
    "  Singapore could learn from, not coverage of Singapore itself.",
    "",
    "When in doubt about topic relevance, say YES. But be strict about excluding Singapore-focused articles.",
    "",
    "Return ONLY valid JSON in this shape:",
    "{\"results\":[{\"n\":1,\"verdict\":\"YES\"},{\"n\":2,\"verdict\":\"NO\"}]}",
    "",
    "Articles:"
  ];

  rows.forEach(function (row, idx) {
    promptLines.push(
      (idx + 1) + ". " +
      String(row[0] || "") +
      " [Source: " + String(row[3] || "") + "]" +
      " [Theme: " + String(row[4] || "") + "]" +
      " [POI: " + String(row[5] || "") + "]" +
      " [Keywords: " + String(row[6] || "") + "]"
    );
  });

  return promptLines.join("\n");
}

function ingest_parseLlmPrefilterVerdicts_(responseText) {
  var verdicts = {};
  var parsed = (typeof safeParseJsonObject_ === "function")
    ? safeParseJsonObject_(responseText)
    : null;

  if (parsed && Array.isArray(parsed.results)) {
    parsed.results.forEach(function (item) {
      var n = Number(item && item.n);
      var verdict = ingest_normalizeLlmPrefilterVerdict_(item && item.verdict);
      if (Number.isFinite(n) && n >= 1 && verdict) {
        verdicts[n] = verdict;
      }
    });
  }

  if (Object.keys(verdicts).length) return verdicts;

  String(responseText || "").split(/\n/).forEach(function (line) {
    var match = line.match(/^\s*(\d+)\s*[:.\-]\s*(YES|NO)\s*$/i);
    if (!match) return;
    verdicts[Number(match[1])] = String(match[2]).toUpperCase();
  });

  return verdicts;
}

function ingest_llmPrefilterArticles_(rows, t0, maxRuntimeMs) {
  var result = { filtered: rows, checked: 0, removed: 0, kept_unfiltered: 0, errors: [] };

  if (typeof aiGenerateJsonBatch_ !== "function") {
    result.errors.push("aiGenerateJsonBatch_ not available; skipping LLM pre-filter.");
    return result;
  }

  var articlesPerPrompt = Math.max(8, Math.min(12, Number(ING_CFG.INGEST_LLM_PREFILTER_BATCH || 10)));
  var promptConcurrency = Math.max(1, Math.min(3, Number(ING_CFG.INGEST_LLM_PREFILTER_PROMPT_CONCURRENCY || 3)));
  var keep = [];
  var safetyMarginMs = 5000;
  var start = 0;

  while (start < rows.length) {
    if (maxRuntimeMs && t0 && ingest_timeRemainingMs_(t0, maxRuntimeMs) <= safetyMarginMs) {
      for (var r = start; r < rows.length; r++) keep.push(rows[r]);
      result.kept_unfiltered = rows.length - start;
      break;
    }

    var promptBatches = [];
    var promptTexts = [];

    while (promptBatches.length < promptConcurrency && start < rows.length) {
      var batch = rows.slice(start, start + articlesPerPrompt);
      promptBatches.push(batch);
      promptTexts.push(ingest_buildLlmPrefilterPrompt_(batch));
      start += batch.length;
    }

    var batchResponses;
    try {
      batchResponses = aiGenerateJsonBatch_(promptTexts, {
        model: getAiModel_(getAiProvider_(), null),
        temperature: 0.1,
        maxOutputTokens: Math.max(220, articlesPerPrompt * 18),
        responseSchema: INGEST_LLM_PREFILTER_RESPONSE_SCHEMA_
      });
    } catch (llmErr) {
      batchResponses = promptBatches.map(function () {
        return { ok: false, text: null, error: String(llmErr && llmErr.message ? llmErr.message : llmErr) };
      });
    }

    promptBatches.forEach(function (batch, batchIdx) {
      var res = batchResponses[batchIdx] || {};
      if (res.ok !== true) {
        result.errors.push("LLM pre-filter batch error: " + String(res.error || "Unknown error"));
        batch.forEach(function (row) { keep.push(row); });
        return;
      }

      var verdicts = ingest_parseLlmPrefilterVerdicts_(res.text);
      batch.forEach(function (row, idx) {
        var verdict = verdicts[idx + 1];
        result.checked++;
        if (verdict === "NO") {
          result.removed++;
        } else {
          keep.push(row);
        }
      });
    });
  }

  result.filtered = keep;
  return result;
}

/* ========= GOOGLE NEWS RSS URL FIX ========= */

function ingest_fixGoogleNewsRssUrl_(url) {
  url = String(url || "").trim();
  if (!url) return url;

  if (!/^https?:\/\/news\.google\.com\/rss\/search/i.test(url)) return url;

  var qMatch    = url.match(/[?&]q=([^&]*)/i);
  var hlMatch   = url.match(/[?&]hl=([^&]*)/i);
  var glMatch   = url.match(/[?&]gl=([^&]*)/i);
  var ceidMatch = url.match(/[?&]ceid=([^&]*)/i);

  var qRaw = qMatch ? qMatch[1] : "";
  var qDecoded = qRaw;
  try { qDecoded = decodeURIComponent(qRaw.replace(/\+/g, "%20")); } catch (e) {}

  var hl = hlMatch ? hlMatch[1] : "en-SG";
  var gl = glMatch ? glMatch[1] : "SG";
  var ceid = ceidMatch ? ceidMatch[1] : "SG:en";

  return (
    "https://news.google.com/rss/search" +
    "?q=" + encodeURIComponent(qDecoded) +
    "&hl=" + encodeURIComponent(hl) +
    "&gl=" + encodeURIComponent(gl) +
    "&ceid=" + encodeURIComponent(ceid)
  );
}

function ingest_shouldSkipAiNoise_(feedUrl, title, desc) {
  var query = ingest_getGoogleNewsQuery_(feedUrl);
  if (!query) return false;

  var queryLower = String(query || "").toLowerCase();
  if (!ingest_queryLooksAiFocused_(queryLower)) return false;

  var text = (String(title || "") + " " + String(desc || "")).toLowerCase();

  var hasImpactSignal = /\b(worker|workers|workforce|workplace|employment|job|jobs|hiring|wages?|reskilling|upskilling|training|productivity|labou?r|union|regulat(?:ion|ory)|policy|tripartite|employer|employee|occupations?)\b/i.test(text);
  if (hasImpactSignal) return false;

  var looksLikeHypeUpdate = /\b(announces?|launch(?:es|ed)?|unveil(?:s|ed)?|rolls?\s+out|introduc(?:es|ed)|major\s+update|feature\s+update|new\s+model|new\s+tool|version\s+\d|funding|valuation|startup\s+raises?|battle\s+heats\s+up|race\s+heats\s+up)\b/i.test(text);

  return looksLikeHypeUpdate;
}

function ingest_getGoogleNewsQuery_(url) {
  var raw = String(url || "").trim();
  if (!/^https?:\/\/news\.google\.com\/rss\/search/i.test(raw)) return "";
  var m = raw.match(/[?&]q=([^&]*)/i);
  if (!m) return "";
  var q = m[1] || "";
  try {
    return decodeURIComponent(String(q).replace(/\+/g, "%20"));
  } catch (e) {
    return String(q || "");
  }
}

function ingest_queryLooksAiFocused_(queryLower) {
  var q = String(queryLower || "");
  if (!q) return false;
  return /(^|[^a-z])(ai|artificial\s+intelligence|gen\s*ai|generative\s+ai|llm|large\s+language\s+model)([^a-z]|$)/i.test(q);
}

/* ========= RSS/ATOM PARSING ========= */

function ingest_getFeedEntries_(root) {
  var channel = ingest_getChildByLocalName_(root, "channel");
  if (channel) {
    var items = ingest_getChildrenByLocalName_(channel, "item");
    if (items.length) return items;
  }

  var rootItems = ingest_getChildrenByLocalName_(root, "item");
  if (rootItems.length) return rootItems;

  var entries = ingest_getChildrenByLocalName_(root, "entry");
  return entries || [];
}

function ingest_getChildByLocalName_(el, localName) {
  if (!el) return null;
  var kids = el.getChildren();
  var target = String(localName || "").toLowerCase();
  for (var i = 0; i < kids.length; i++) {
    var k = kids[i];
    if (!k.getName) continue;
    var kName = ingest_getLocalName_(k);
    if (kName && kName.toLowerCase() === target) return k;
  }
  return null;
}

function ingest_getChildrenByLocalName_(el, localName) {
  if (!el) return [];
  var out = [];
  var kids = el.getChildren();
  var target = String(localName || "").toLowerCase();
  for (var i = 0; i < kids.length; i++) {
    var k = kids[i];
    if (!k.getName) continue;
    var kName = ingest_getLocalName_(k);
    if (kName && kName.toLowerCase() === target) out.push(k);
  }
  return out;
}

function ingest_getChildTextAny_(element, names) {
  try {
    for (var i = 0; i < names.length; i++) {
      var child = ingest_getChildByLocalName_(element, names[i]);
      if (child) {
        var t = String(child.getText() || "").trim();
        if (t) return t;
      }
    }
    return "";
  } catch (e) {
    return "";
  }
}

function ingest_getEntryLink_(entry) {
  var rssLink = ingest_getChildTextAny_(entry, ["link"]);
  if (rssLink) return rssLink;

  var linkEls = ingest_getChildrenByLocalName_(entry, "link");
  if (linkEls.length) {
    var preferred = null;
    for (var i = 0; i < linkEls.length; i++) {
      var linkEl = linkEls[i];
      var rel = "";
      try {
        var relAttr = linkEl.getAttribute("rel");
        rel = relAttr ? String(relAttr.getValue() || "").trim().toLowerCase() : "";
      } catch (e) {}

      if (!rel || rel === "alternate") {
        preferred = linkEl;
        break;
      }

      if (!preferred) preferred = linkEl;
    }

    if (preferred) {
      try {
        var hrefAttr = preferred.getAttribute("href");
        if (hrefAttr) {
          var v = String(hrefAttr.getValue() || "").trim();
          if (v) return v;
        }
      } catch (e) {}

      var t = String(preferred.getText() || "").trim();
      if (t) return t;
    }
  }

  var guid = ingest_getChildTextAny_(entry, ["guid", "id"]);
  return guid || "";
}

function ingest_detectSourceFromEntry_(entry) {
  try {
    var src = ingest_getChildByLocalName_(entry, "source");
    if (src) {
      var t1 = String(src.getText() || "").trim();
      if (t1) return t1;

      var srcTitle = ingest_getChildByLocalName_(src, "title");
      if (srcTitle) {
        var t2 = String(srcTitle.getText() || "").trim();
        if (t2) return t2;
      }
    }

    var author = ingest_getChildByLocalName_(entry, "author");
    if (author) {
      var name = ingest_getChildByLocalName_(author, "name");
      if (name) {
        var t3 = String(name.getText() || "").trim();
        if (t3) return t3;
      }
    }

    return "";
  } catch (e) {
    return "";
  }
}

function ingest_getLocalName_(el) {
  if (!el || !el.getName) return "";
  var name = String(el.getName() || "");
  if (!name) return "";
  var parts = name.split(":");
  return parts[parts.length - 1];
}
