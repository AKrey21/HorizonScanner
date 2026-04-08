/*********************************
 * DemoService.gs — Demo mode fixture loader
 *
 * Activated via Script Property DEMO_MODE=true.
 * Reads the existing Raw Articles sheet, clears it,
 * fires real progress events (with short delays),
 * then writes the same data back — simulating the
 * full ingest + LLM scoring pipeline in ~10s.
 *********************************/

/**
 * Returns whether demo mode is active.
 * Called by frontend on bootstrap to decide which flow to use.
 */
function ui_isDemoMode_v1() {
  return { ok: true, demo: isDemoMode_() };
}

/**
 * Simulates the full ingest + scoring pipeline using existing sheet data.
 * 1. Reads all rows (including LLM columns) from Raw Articles
 * 2. Clears the sheet
 * 3. Fires progress phases via ingest_setProgress_() with sleep delays
 * 4. Writes the same rows back
 * 5. Returns a response shaped like the real pipeline
 */
function ui_loadDemoFixtures_v1() {
  try {
    if (!isDemoMode_()) {
      return { ok: false, message: "Demo mode is not enabled. Set DEMO_MODE=true in Script Properties." };
    }

    var ss = getSpreadsheet_();
    var sh = ss.getSheetByName(repo_getRawSheetName_());
    if (!sh) {
      return { ok: false, message: "Raw Articles sheet not found." };
    }

    // ── 1. Snapshot all existing data (header + body) ──
    var lastRow = sh.getLastRow();
    var lastCol = Math.max(1, sh.getLastColumn());
    if (lastRow < 2) {
      return { ok: false, message: "No articles in Raw Articles sheet to demo with." };
    }

    var headerRow = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var bodyData  = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    var articleCount = bodyData.length;

    // Count recommended articles for stats
    var llmCols = raw_ensureLlmColumns_(sh, headerRow.map(function(v) { return String(v || ""); }));
    var recommended = 0;
    bodyData.forEach(function(row) {
      var rec = String(row[llmCols.recommendation - 1] || "").toLowerCase().trim();
      if (rec === "publish" || rec === "maybe" || rec === "yes") recommended++;
    });

    // ── 2. Clear the sheet ──
    ingest_setProgress_("init", "Loading theme rules and feed list…");
    Utilities.sleep(800);

    sh.getRange(2, 1, lastRow - 1, lastCol).clearContent();
    SpreadsheetApp.flush();

    // ── 3. Animate progress phases ──
    var feedBatches = Math.min(3, Math.max(1, Math.ceil(articleCount / 8)));

    ingest_setProgress_("feeds", "Fetching feeds… batch 1/" + feedBatches);
    Utilities.sleep(1200);

    if (feedBatches >= 2) {
      ingest_setProgress_("feeds", "Fetching feeds… batch 2/" + feedBatches + " (" + Math.floor(articleCount / 2) + " entries parsed)");
      Utilities.sleep(1000);
    }

    if (feedBatches >= 3) {
      ingest_setProgress_("feeds", "Fetching feeds… batch 3/" + feedBatches + " (" + articleCount + " entries parsed)");
      Utilities.sleep(800);
    }

    ingest_setProgress_("feeds_done", articleCount + " entries from " + feedBatches + " feed batches");
    Utilities.sleep(600);

    ingest_setProgress_("enrich", "Enriching borderline articles…");
    Utilities.sleep(1000);

    ingest_setProgress_("write", "Writing " + articleCount + " articles to sheet…");
    Utilities.sleep(500);

    // ── 4. Write the same data back ──
    sh.getRange(2, 1, bodyData.length, lastCol).setValues(bodyData);
    SpreadsheetApp.flush();

    ingest_setProgress_("llm_filter", "AI relevance pre-filter… (" + articleCount + " articles)");
    Utilities.sleep(1200);

    ingest_setProgress_("done", articleCount + " articles loaded, " + recommended + " recommended");
    Utilities.sleep(300);

    return {
      ok: true,
      fixtureCount: articleCount,
      recommended: recommended,
      message: "Demo fixtures loaded"
    };
  } catch (e) {
    Logger.log("ui_loadDemoFixtures_v1 error: " + e);
    ingest_setProgress_("error", String(e));
    return { ok: false, message: String(e) };
  }
}
