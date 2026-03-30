/*********************************
 * RawLlmSearch.gs — LLM-based ranking for Raw Articles
 * - Uses AIService.aiGenerateJson_()
 * - Optionally fetches article text
 *********************************/

/* ========= LLM PROMPT BUILDER =========
 * Single source of truth for all scoring prompts.
 * mode: "full" (raw articles) | "score_only" (minimal JSON)
 */
const LLM_GUIDE_CORE = [
  "“FutureScans@MOM Article Rater”",
  "",
  "Goal: Given ONE news article (title + url + date + source + text/snippet + existing Theme/POI labels), decide if it suits a weekly workforce/workplace/future-of-work horizon scan for Singapore’s Ministry of Manpower.",
  "",
  "EDITORIAL CRITERIA — an article is worth publishing if it is strong on ANY ONE of these five:",
  "(i) International Learning: a new programme, scheme, or policy from another economy that Singapore could learn from",
  "(ii) Novelty & Trends: a genuinely new trend, working model, or development not yet widely discussed (skip repetitive coverage of established topics unless substantially new)",
  "(iii) Thought Leadership: innovative, original analysis or perspective on work, organisations, management, or labour issues",
  "(iv) Research & Evidence: substantial research findings on labour, employment, or workplace issues",
  "(v) Comparative Insights: meaningful insights into how other labour markets or economies handle workforce/workplace issues",
  "",
  "An article only needs to be strong on ONE criterion to merit “publish.” Do NOT require all five.",
  "",
  "ARTICLE TYPE: classify as one of: research, thought_leadership, policy_brief, news_report, opinion, case_study",
  "",
  "Avoid pure politics, celebrity gossip, stock/earnings-only pieces, and generic career self-help.",
  "For AI stories, skip hype-only product updates unless they include concrete workforce/workplace/policy implications.",
  "",
  "Theme/POI labels are pre-assigned; DO NOT re-classify. Focus on scoring and recommendation only.",
  "Output MUST be valid JSON only (no markdown, no commentary). If text is missing/too short, still score and set uncertainty=\"high\".",
  "",
  "GATES (gate_pass must be true for publish/maybe):",
  "1) topic_relevance >= 2 (0=unrelated, 1=tangential, 2=clearly relevant, 3=strongly central)",
  "2) not primarily unrelated politics, celebrity gossip, stock/earnings-only, or generic self-help",
  "3) has at least ONE of: actionable lever, credible evidence, genuine insight, or clear policy implication",
  "4) if AI-related, must include concrete workforce/workplace/policy implications (not just product hype)",
  "5) NOT primarily about Singapore — this scanner seeks international/overseas articles that Singapore could learn from. Articles focused on Singapore domestic news, Singapore government announcements, or Singapore-specific events should FAIL this gate. Exception: articles that compare Singapore with other countries as part of a broader international analysis may pass.",
  "",
  "SCORING (0–100) via six dimensions:",
  "- international_learning (0–20): transferable programmes, schemes, or policies from other economies",
  "- novelty_and_trends (0–25): genuinely new trend, model, or emerging issue; score LOW for well-trodden ground",
  "- thought_leadership (0–15): innovative original analysis or fresh perspective",
  "- research_evidence (0–20): substantial credible research findings",
  "- comparative_insights (0–10): meaningful cross-country or cross-sector comparison",
  "- source_credibility (0–10): reliability and authority of source",
  "",
  "publish_recommendation:",
  "- “publish” if gate_pass AND (final_score >= 65 OR any single dimension is outstanding — near its max)",
  "- “maybe” if gate_pass AND final_score 45–64",
  "- “skip” otherwise",
  "An article outstanding on one dimension (e.g. 18+ on international_learning, 22+ on novelty_and_trends) earns “publish” even if other dimensions are low."
].join("\n");

const LLM_FULL_WRITING_RULES = [
  "",
  "WRITING RULES:",
  "- relevance_sg_mom: 30–40 words, plain English, no “This article says…”.",
  "- summary: 80–90 words, neutral, 1–2 **bolded** phrases.",
  "- score_reasons: max 5 bullets, each max 14 words, concrete signals. Lead with which criterion (i–v) the article best matches."
].join("\n");

const LLM_FULL_SCHEMA = [
  "",
  "RETURN JSON: {title,url,date,source,theme,poi,article_type, gate_pass(bool),topic_relevance(0-3),",
  "international_learning,novelty_and_trends,thought_leadership,research_evidence,",
  "comparative_insights,source_credibility,final_score,",
  "publish_recommendation,uncertainty, relevance_sg_mom,summary,score_reasons[]}",
  "",
  "Rate using ONLY provided inputs. If irrelevant, keep relevance_sg_mom and summary short but valid."
].join("\n");

const LLM_SCORE_ONLY_SCHEMA = [
  "",
  "RETURN JSON: {gate_pass(bool),topic_relevance(0-3),article_type,final_score,publish_recommendation,uncertainty}",
  "",
  "Rate using ONLY provided inputs."
].join("\n");

// Assembled prompt (defaults — may be overridden via Settings > Prompt Editor)
const RAW_LLM_GUIDE_TEXT          = LLM_GUIDE_CORE + LLM_FULL_WRITING_RULES + LLM_FULL_SCHEMA;
const RAW_LLM_SCORE_ONLY_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_SCORE_ONLY_SCHEMA;

function getRawLlmGuideText_() {
  var core = getCustomPrompt_("PROMPT_ARTICLE_SCORING", LLM_GUIDE_CORE);
  return core + LLM_FULL_WRITING_RULES + LLM_FULL_SCHEMA;
}

function getRawLlmScoreOnlyGuideText_() {
  var core = getCustomPrompt_("PROMPT_ARTICLE_SCORING", LLM_GUIDE_CORE);
  return core + LLM_SCORE_ONLY_SCHEMA;
}

const RAW_LLM_MAX_TEXT_CHARS = 6000;
const RAW_LLM_SCORE_MAX_TEXT_CHARS = 1200;
const RAW_LLM_RANK_CACHE_KEY = "RAW_LLM_RANK_CACHE_V1";
const RAW_LLM_RANK_PROGRESS_KEY = "RAW_LLM_RANK_PROGRESS_V1";
const RAW_LLM_RANK_TIME_BUDGET_MS = 45000;
const RAW_LLM_RANK_SAFETY_MARGIN_MS = 5000;
const RAW_LLM_PARALLEL_BATCH_SIZE = 8;
const RAW_LLM_RANK_SHEET = "Raw LLM Rank Cache";
const RAW_LLM_RANK_META_SHEET = "Raw LLM Rank Meta";
const RAW_LLM_RANK_PROGRESS_SHEET = "Raw LLM Rank Progress";
const RAW_LLM_SCORE_COL = "LLM Score";
const RAW_LLM_REC_COL = "LLM Recommendation";
const RAW_LLM_SUMMARY_COL = "LLM Summary";
const RAW_LLM_REASONS_COL = "LLM Reasons";
const RAW_LLM_CARD_RESPONSE_SCHEMA = {
  type: "object",
  properties: {
    final_score: { type: "number" },
    publish_recommendation: { type: "string" },
    article_type: { type: "string" },
    summary: { type: "string" },
    score_reasons: {
      type: "array",
      items: { type: "string" }
    }
  },
  required: ["final_score", "publish_recommendation", "article_type", "summary", "score_reasons"]
};

function raw_normalizePublishRecommendation_(value) {
  const rec = String(value || "").trim().toLowerCase();
  if (!rec) return "";
  if (rec === "publish" || rec.includes("publish") || rec === "yes" || rec === "y") return "publish";
  if (rec === "maybe" || rec.includes("maybe")) return "maybe";
  if (rec === "skip" || rec.includes("skip") || rec.includes("no")) return "skip";
  return "";
}


function raw_normalizeScoredLlmPayload_(parsed, fallback) {
  const safe = parsed && typeof parsed === "object" ? parsed : {};
  const scoreRaw = Number(safe.final_score);
  const finalScore = Number.isFinite(scoreRaw) ? Math.max(0, Math.min(100, scoreRaw)) : 0;

  let recommendation = raw_normalizePublishRecommendation_(safe.publish_recommendation || safe.recommendation);
  if (!recommendation) recommendation = "skip";

  const summaryFallback = String((fallback && fallback.summary) || "").trim();
  const summary = String(safe.summary || "").trim() || summaryFallback;

  const reasons = Array.isArray(safe.score_reasons)
    ? safe.score_reasons.map((x) => String(x || "").trim()).filter(Boolean)
    : [];
  const reasonsSafe = reasons.length
    ? reasons
    : [
        recommendation === "skip"
          ? "Insufficient workforce/workplace relevance based on available evidence."
          : "Recommendation based on available workforce/workplace signals and evidence."
      ];

  return Object.assign({}, safe, {
    final_score: finalScore,
    publish_recommendation: recommendation,
    recommendation: recommendation,
    summary: summary,
    score_reasons: reasonsSafe
  });
}

function ui_runRawArticlesLlmRank_v2_legacy_(payload) {
  try {
    const prompt = String(payload?.prompt || "").trim();
    if (!prompt) return { ok: false, message: "Missing prompt." };

    const topN = 0;
    const fetchText = payload?.fetchText === true;
    const scoreFetchText = fetchText;
    const sectorBy = raw_normalizeSectorBy_(payload?.sectorBy);
    const onlyMissingLlm = payload?.onlyMissingLlm === true;

    const raw = ui_getRawArticles_bootstrap_v1();
    if (!raw || raw.ok !== true) {
      return { ok: false, message: raw?.message || "Failed to load raw articles." };
    }
    const rows = Array.isArray(raw.rows) ? raw.rows : [];

    const existingCachePayload = raw_readLlmRankSheet_();
    const existingResults = Array.isArray(existingCachePayload?.results) ? existingCachePayload.results : [];
    const scoredByLink = new Map();
    existingResults.forEach((item) => {
      const linkNorm = normalizeLink_(item?.url || item?.link);
      if (linkNorm) scoredByLink.set(linkNorm, item);
    });

    const pendingRows = [];
    const scored = [];
    const scoredKeys = new Set();
    const pushScored = (item) => {
      const rowIndex = Number(item?.row_index);
      const keyBase = Number.isFinite(rowIndex) ? `idx:${rowIndex}` : `key:${String(item?.key || "")}`;
      if (scoredKeys.has(keyBase)) return;
      scoredKeys.add(keyBase);
      scored.push(item);
    };

    rows.forEach((row, idx) => {
      const sheetScoreRaw = Number(row?.llmScore);
      const sheetRecRaw = String(row?.llmRecommendation || "").trim();
      const sheetSummaryRaw = String(row?.llmSummary || "").trim();
      const sheetReasonsRaw = Array.isArray(row?.llmReasons)
        ? row.llmReasons.map((x) => String(x || "").trim()).filter(Boolean)
        : String(row?.llmReasons || "")
            .split(/[|\n•;]/g)
            .map((x) => String(x || "").trim())
            .filter(Boolean);
      const sheetHasAllOutputs = Number.isFinite(sheetScoreRaw)
        && sheetRecRaw.length > 0
        && sheetSummaryRaw.length > 0
        && sheetReasonsRaw.length > 0;

      if (sheetHasAllOutputs) {
        pushScored({
          key: row.link || row.title,
          title: String(row?.title || ""),
          url: String(row?.link || row?.url || ""),
          theme: String(row?.theme || ""),
          poi: String(row?.poi || ""),
          llm: raw_normalizeScoredLlmPayload_({
            final_score: sheetScoreRaw,
            publish_recommendation: sheetRecRaw,
            summary: sheetSummaryRaw,
            score_reasons: sheetReasonsRaw
          }, {
            summary: raw_buildFallbackSummary_(row, row)
          }),
          row_index: idx
        });
        return;
      }

      if (onlyMissingLlm) {
        pendingRows.push({ row, row_index: idx, sector: raw_getRowSectorKey_(row, sectorBy) });
        return;
      }

      const linkNorm = normalizeLink_(row?.link || row?.url);
      const cached = (linkNorm && scoredByLink.get(linkNorm)) || null;
      const cachedLlm = cached?.llm || {};
      const cachedHasScore = Number.isFinite(Number(cachedLlm?.final_score));
      const cachedHasRec = String(cachedLlm?.publish_recommendation || cachedLlm?.recommendation || "").trim().length > 0;
      const cachedHasSummary = String(cachedLlm?.summary || "").trim().length > 0;
      const cachedHasReasons = Array.isArray(cachedLlm?.score_reasons)
        ? cachedLlm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean).length > 0
        : false;

      if (cached && cachedHasScore && cachedHasRec && cachedHasSummary && cachedHasReasons) {
        pushScored({
          key: row.link || row.title,
          title: String(cached?.title || row?.title || ""),
          url: String(cached?.url || row?.link || ""),
          theme: String(cached?.theme || row?.theme || ""),
          poi: String(cached?.poi || row?.poi || ""),
          llm: cached?.llm || {},
          row_index: idx
        });
      } else {
        pendingRows.push({ row, row_index: idx, sector: raw_getRowSectorKey_(row, sectorBy) });
      }
    });

    const startedAt = Date.now();
    const rawBudgetMs = Number(payload?.timeBudgetMs || 0);
    const effectiveTimeBudgetMs = Number.isFinite(rawBudgetMs) && rawBudgetMs > 0
      ? Math.max(10000, Math.min(rawBudgetMs, RAW_LLM_RANK_TIME_BUDGET_MS))
      : RAW_LLM_RANK_TIME_BUDGET_MS;
    const errors = [];
    const scoredThisRun = [];
    const progress = raw_getLlmRankProgress_();
    const sameJob = progress &&
      progress.prompt === prompt &&
      progress.topN === topN &&
      progress.fetchText === fetchText &&
      raw_normalizeSectorBy_(progress.sectorBy) === sectorBy;

    if (!sameJob && progress) {
      raw_clearLlmRankProgress_();
    }

    const progressScored = sameJob && Array.isArray(progress?.scored) ? progress.scored : [];
    if (progressScored.length) progressScored.forEach((item) => pushScored(item));

    let promptChars = sameJob ? Number(progress?.promptChars || 0) : 0;

    const sectors = new Map();
    pendingRows.forEach((entry) => {
      const key = String(entry?.sector || "Unspecified");
      if (!sectors.has(key)) sectors.set(key, []);
      sectors.get(key).push(entry);
    });
    const sectorOrder = Array.from(sectors.keys()).sort((a, b) => a.localeCompare(b));

    // Always start from cursor 0: previously-scored articles are already excluded
    // from pendingRows (via sheet data), so the sector list changes between runs.
    // Restoring a saved cursor/index into a different ordering would skip sectors.
    let sectorCursor = 0;
    let nextIndex = 0;

    const parallelBatchSize = Math.max(1, RAW_LLM_PARALLEL_BATCH_SIZE || 5);

    while (sectorCursor < sectorOrder.length) {
      const currentSector = sectorOrder[sectorCursor] || "Unspecified";
      const sectorRows = sectors.get(currentSector) || [];
      if (nextIndex >= sectorRows.length) {
        sectorCursor += 1;
        nextIndex = 0;
        continue;
      }

      for (let i = nextIndex; i < sectorRows.length; /* advanced inside */) {
        if (Date.now() - startedAt > effectiveTimeBudgetMs) {
          nextIndex = i;
          break;
        }

        // --- Collect a batch of articles to score in parallel ---
        const batchEnd = Math.min(i + parallelBatchSize, sectorRows.length);
        const batchEntries = [];
        const batchArticles = [];
        const batchPrompts = [];

        for (let b = i; b < batchEnd; b++) {
          const entry = sectorRows[b] || {};
          const row = entry.row || {};
          const article = raw_buildLlmArticle_(row, scoreFetchText);
          const llmPrompt = raw_buildLlmScorePrompt_(prompt, article);
          promptChars += llmPrompt.length;
          batchEntries.push(entry);
          batchArticles.push(article);
          batchPrompts.push(llmPrompt);
        }

        // --- Fire all LLM requests in parallel ---
        let batchResults;
        try {
          batchResults = aiGenerateJsonBatch_(batchPrompts, { model: getAiModel_(getAiProvider_(), null), maxOutputTokens: 1200, responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA });
        } catch (err) {
          errors.push(`[${currentSector}] Parallel batch scoring failed: ${String(err?.message || err)}`);
          batchResults = batchPrompts.map(() => ({ ok: false, text: null, error: String(err?.message || err) }));
        }

        // --- Collect failed items for retry with text fetch ---
        const retryIndices = [];
        const retryArticles = [];
        const retryPrompts = [];
        const parsedResults = new Array(batchEntries.length);

        for (let r = 0; r < batchEntries.length; r++) {
          const res = batchResults[r] || {};
          let parsed = null;
          if (res.ok && res.text) {
            parsed = safeParseJsonObject_(res.text);
          }
          if (!parsed && res.error) {
            errors.push(`[${currentSector}] First-pass scoring failed: ${res.error}`);
          }

          if (!parsed && !scoreFetchText) {
            // Queue for retry with full article text
            const entry = batchEntries[r];
            const row = entry.row || {};
            const retryArticle = raw_buildLlmArticle_(row, true);
            const retryPrompt = raw_buildLlmScorePrompt_(prompt, retryArticle);
            promptChars += retryPrompt.length;
            retryIndices.push(r);
            retryArticles.push(retryArticle);
            retryPrompts.push(retryPrompt);
          } else {
            parsedResults[r] = parsed;
          }
        }

        // --- Retry failed items in parallel (with fetched text) ---
        if (retryPrompts.length > 0) {
          let retryResults;
          try {
            retryResults = aiGenerateJsonBatch_(retryPrompts, { model: getAiModel_(getAiProvider_(), null), maxOutputTokens: 1200, responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA });
          } catch (err) {
            errors.push(`[${currentSector}] Parallel retry scoring failed: ${String(err?.message || err)}`);
            retryResults = retryPrompts.map(() => ({ ok: false, text: null, error: String(err?.message || err) }));
          }

          for (let ri = 0; ri < retryIndices.length; ri++) {
            const origIdx = retryIndices[ri];
            const res = retryResults[ri] || {};
            let parsed = null;
            if (res.ok && res.text) {
              parsed = safeParseJsonObject_(res.text);
            }
            if (!parsed && res.error) {
              errors.push(`[${currentSector}] Retry scoring failed: ${res.error}`);
            }
            if (parsed) {
              parsedResults[origIdx] = parsed;
              batchArticles[origIdx] = retryArticles[ri];
            }
          }
        }

        // --- Finalize all results in the batch ---
        for (let f = 0; f < batchEntries.length; f++) {
          const entry = batchEntries[f];
          const row = entry.row || {};
          const article = batchArticles[f];
          let parsed = parsedResults[f];

          if (!parsed) {
            errors.push(`[${currentSector}] No JSON parsed for: ${article.url || article.title}`);
            parsed = {
              final_score: 0,
              publish_recommendation: "skip",
              summary: raw_buildFallbackSummary_(article, row),
              score_reasons: ["LLM output unavailable; defaulted to skip. Please review manually."]
            };
          }

          const llm = raw_normalizeScoredLlmPayload_(parsed, {
            summary: raw_buildFallbackSummary_(article, row)
          });

          const scoredRowIndex = Number(entry.row_index || 0);
          const scoredItem = {
            key: row.link || row.title,
            title: article.title,
            url: article.url,
            theme: article.theme,
            poi: article.poi,
            llm,
            row_index: scoredRowIndex
          };
          pushScored(scoredItem);
          scoredThisRun.push(scoredItem);
        }

        i = batchEnd;
        nextIndex = batchEnd;
      }

      if (Date.now() - startedAt > effectiveTimeBudgetMs) {
        break;
      }

      if (nextIndex >= sectorRows.length) {
        sectorCursor += 1;
        nextIndex = 0;
      }
    }

    if (sectorCursor < sectorOrder.length) {
      const currentSector = sectorOrder[sectorCursor] || "Unspecified";
      try {
        raw_writeScoredLlmToRawSheet_(scoredThisRun);
      } catch (err) {
        errors.push(`Sheet write warning: ${String(err?.message || err)}`);
      }
      raw_setLlmRankProgress_({
        prompt,
        topN,
        fetchText,
        sectorBy,
        sectorCursor,
        nextIndex,
        promptChars,
        scored: scoredThisRun,
        errors: errors.slice(0, 50)
      });
      return {
        ok: true,
        status: "in_progress",
        meta: {
          prompt,
          requested_top_n: topN || null,
          sector_by: sectorBy,
          sector_current: currentSector,
          sector_cursor: sectorCursor,
          sector_total: sectorOrder.length,
          sector_pending_rows: (sectors.get(currentSector) || []).length,
          recommended_total: scored.filter((item) => isLlmRecommended_(item?.llm || {})).length,
          scored_total: scored.length,
          total_rows: rows.length,
          pending_rows: pendingRows.length,
          next_index: nextIndex,
          prompt_chars_total: promptChars,
          tokens_estimate: estimateTokensFromChars_(promptChars),
          source: "Raw Articles",
          savedAt: new Date().toISOString()
        },
        results: [],
        errors
      };
    }

    const recommendedCandidates = scored
      .filter((item) => isLlmRecommended_(item?.llm || {}))
      .sort((a, b) => (Number(b?.llm?.final_score || 0) - Number(a?.llm?.final_score || 0)));

    const results = recommendedCandidates.map((item) => ({
      key: item?.key || "",
      title: item?.title || "",
      url: item?.url || "",
      theme: item?.theme || "",
      poi: item?.poi || "",
      llm: item?.llm || {}
    }));

    const meta = {
      prompt,
      requested_top_n: topN || null,
      sector_by: sectorBy,
      sector_total: sectorOrder.length,
      recommended_total: recommendedCandidates.length,
      scored_total: scored.length,
      scored_top_n: results.length,
      total_rows: rows.length,
      pending_rows: pendingRows.length,
      score_fetch_text: scoreFetchText,
      top_n_fetch_text: false,
      prompt_chars_total: promptChars,
      tokens_estimate: estimateTokensFromChars_(promptChars),
      source: "Raw Articles",
      savedAt: new Date().toISOString()
    };
    try {
      raw_writeScoredLlmToRawSheet_(scoredThisRun);
    } catch (err) {
      errors.push(`Sheet write warning: ${String(err?.message || err)}`);
    }
    raw_clearLlmRankProgress_();
    raw_saveLlmRankCache_({ results, meta });

    return {
      ok: true,
      status: "done",
      meta,
      results,
      errors
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_runRawArticleLlmThoughts_v1(payload) {
  try {
    const id = Number(payload?.id || 0);
    if (!Number.isFinite(id) || id < 2) return { ok: false, message: "Invalid article id." };

    const prompt = String(payload?.prompt || "").trim() ||
      "Score each article for executive horizon-scanning relevance and set publish_recommendation to publish, maybe, or skip.";
    const fetchText = payload?.fetchText === true;

    const raw = ui_getRawArticles_bootstrap_v1();
    if (!raw || raw.ok !== true) {
      return { ok: false, message: raw?.message || "Failed to load raw articles." };
    }

    const rows = Array.isArray(raw.rows) ? raw.rows : [];
    const rowIndex = rows.findIndex((r) => Number(r?.id || 0) === id);
    if (rowIndex < 0) return { ok: false, message: `Article not found for id ${id}.` };

    const row = rows[rowIndex] || {};
    let effectiveFetchText = fetchText;
    let article = raw_buildLlmArticle_(row, effectiveFetchText);
    let llmPrompt = raw_buildLlmPrompt_(prompt, article);
    let responseText = aiGenerateJson_(llmPrompt, {
      model: getAiModel_(getAiProvider_(), null),
      maxOutputTokens: 1200,
      responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
    });
    let parsed = safeParseJsonObject_(responseText);
    if (!parsed) return { ok: false, message: "No JSON parsed from LLM response." };

    const parsedSummary = String(parsed.summary || "").trim();
    const parsedReasons = Array.isArray(parsed.score_reasons)
      ? parsed.score_reasons.map((x) => String(x || "").trim()).filter(Boolean)
      : [];

    if (!effectiveFetchText && !parsedSummary && !parsedReasons.length) {
      // fallback retry: fetch full article text and try once more for richer output
      effectiveFetchText = true;
      article = raw_buildLlmArticle_(row, effectiveFetchText);
      llmPrompt = raw_buildLlmPrompt_(prompt, article);
      responseText = aiGenerateJson_(llmPrompt, {
        model: getAiModel_(getAiProvider_(), null),
        maxOutputTokens: 1200,
        responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
      });
      const parsedRetry = safeParseJsonObject_(responseText);
      if (parsedRetry) parsed = parsedRetry;
    }

    const llm = raw_normalizeScoredLlmPayload_(parsed, {
      summary: raw_buildFallbackSummary_(article, row)
    });

    const scoredItem = {
      key: row.link || row.title,
      title: article.title,
      url: article.url,
      theme: article.theme,
      poi: article.poi,
      llm,
      row_index: rowIndex
    };

    raw_writeScoredLlmToRawSheet_([scoredItem]);

    const llmRecommendation = String(llm.publish_recommendation || llm.recommendation || "").trim();
    const fallbackSummary = String(row.llmSummary || "").trim();
    const llmSummary = String(llm.summary || "").trim() || fallbackSummary;
    const llmReasons = Array.isArray(llm.score_reasons)
      ? llm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean)
      : [];
    const llmReasonsSafe = llmReasons.length
      ? llmReasons
      : (Array.isArray(row.llmReasons) ? row.llmReasons.map((x) => String(x || "").trim()).filter(Boolean) : []);

    return {
      ok: true,
      row: {
        id,
        llmScore: Number(llm.final_score || 0),
        llmRecommendation,
        llmRecommended: isLlmRecommended_(llm),
        llmSummary,
        llmReasons: llmReasonsSafe
      },
      meta: {
        source: "Raw Articles",
        updated_row_id: id,
        fetchText: effectiveFetchText,
        savedAt: new Date().toISOString()
      }
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function raw_normalizeSectorBy_(value) {
  const key = String(value || "theme").trim().toLowerCase();
  if (["theme", "poi", "source"].includes(key)) return key;
  return "theme";
}

function raw_getRowSectorKey_(row, sectorBy) {
  const safe = row || {};
  if (sectorBy === "poi") return String(safe.poi || "Unspecified").trim() || "Unspecified";
  if (sectorBy === "source") return String(safe.source || "Unspecified").trim() || "Unspecified";
  return String(safe.theme || "Unspecified").trim() || "Unspecified";
}

function raw_writeScoredLlmToRawSheet_legacy_(scoredItems) {
  const items = Array.isArray(scoredItems) ? scoredItems : [];
  if (!items.length) return;

  const ss = getSpreadsheet_();
  const sheetName = (typeof getRawArticlesSheetName_ === "function") ? getRawArticlesSheetName_() : "Raw Articles";
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return;

  const lastRow = sh.getLastRow();
  const lastCol = Math.max(1, sh.getLastColumn());
  if (lastRow < 1) return;

  const headerValues = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map((v) => String(v || "").trim());
  const llmCols = raw_ensureLlmColumns_(sh, headerValues);
  const rowColCount = sh.getLastColumn();

  const bodyRows = Math.max(0, sh.getLastRow() - 1);
  if (!bodyRows) return;
  const body = sh.getRange(2, 1, bodyRows, rowColCount).getDisplayValues();
  const rowByLink = new Map();

  const linkCol = raw_findHeaderIndex_(headerValues, ["link", "url", "article url", "article_url", "source url", "source_url"]);
  const linkColIdx = Math.max(0, Number(linkCol || 2) - 1);

  body.forEach((row, idx) => {
    const rowNo = idx + 2;
    const link = String((row[linkColIdx] || "")).trim();
    const linkNorm = normalizeLink_(link);
    if (linkNorm && !rowByLink.has(linkNorm)) rowByLink.set(linkNorm, { rowNo, row });
  });

  const updates = [];
  items.forEach((item) => {
    const llm = item?.llm || {};
    const linkNorm = normalizeLink_(item?.url || item?.link);
    let rowMeta = linkNorm ? rowByLink.get(linkNorm) : null;

    if (!rowMeta) {
      const rowIndex = Number(item?.row_index);
      if (Number.isFinite(rowIndex) && rowIndex >= 0 && rowIndex < body.length) {
        rowMeta = { rowNo: rowIndex + 2, row: body[rowIndex] };
      }
    }

    const rowNo = rowMeta?.rowNo;
    if (!rowNo) return;

    const existing = Array.isArray(rowMeta?.row) ? rowMeta.row : [];
    const existingRecommendation = String(existing[llmCols.recommendation - 1] || "").trim();
    const existingSummary = String(existing[llmCols.summary - 1] || "").trim();
    const existingReasons = String(existing[llmCols.reasons - 1] || "").trim();

    const reasons = Array.isArray(llm.score_reasons)
      ? llm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean).join(" | ")
      : "";
    const scoreNum = Number(llm.final_score);
    const score = Number.isFinite(scoreNum) ? scoreNum : "";
    const recommendationNorm = raw_normalizePublishRecommendation_(llm.publish_recommendation || llm.recommendation);
    const recommendationRaw = recommendationNorm || "skip";
    const summaryRaw = String(llm.summary || "").trim();

    const recommendation = recommendationRaw || existingRecommendation;
    const summary = summaryRaw || existingSummary;
    const reasonsSafe = reasons || existingReasons || "Insufficient structured reasons returned; review summary.";

    updates.push({
      rowNo,
      score,
      recommendation,
      summary,
      reasons: reasonsSafe
    });
  });

  if (!updates.length) return;

  // Sort by row number so contiguous rows can be batched into single setValues calls.
  updates.sort((a, b) => a.rowNo - b.rowNo);

  // Batch contiguous rows for fewer GAS API calls.
  // Only safe when the 4 LLM columns are adjacent (no non-LLM columns in between).
  const colOrder = [llmCols.score, llmCols.recommendation, llmCols.summary, llmCols.reasons];
  const minCol = Math.min(...colOrder);
  const maxCol = Math.max(...colOrder);
  const colSpan = maxCol - minCol + 1;
  const colsAreContiguous = colSpan === 4;

  let batchStart = 0;
  while (batchStart < updates.length) {
    let batchEnd = batchStart + 1;
    if (colsAreContiguous) {
      while (batchEnd < updates.length && updates[batchEnd].rowNo === updates[batchEnd - 1].rowNo + 1) {
        batchEnd += 1;
      }
    }

    const batchLen = batchEnd - batchStart;
    const firstRow = updates[batchStart].rowNo;

    if (colsAreContiguous && batchLen >= 2) {
      // Batch write: single setValues call for the contiguous block
      const values = [];
      for (let i = batchStart; i < batchEnd; i += 1) {
        const u = updates[i];
        const rowVals = new Array(4).fill("");
        rowVals[llmCols.score - minCol] = u.score;
        rowVals[llmCols.recommendation - minCol] = u.recommendation;
        rowVals[llmCols.summary - minCol] = u.summary;
        rowVals[llmCols.reasons - minCol] = u.reasons;
        values.push(rowVals);
      }
      sh.getRange(firstRow, minCol, batchLen, 4).setValues(values);
    } else {
      // Non-contiguous LLM columns or single row: individual setValue calls
      for (let i = batchStart; i < batchEnd; i += 1) {
        const u = updates[i];
        sh.getRange(u.rowNo, llmCols.score, 1, 1).setValue(u.score);
        sh.getRange(u.rowNo, llmCols.recommendation, 1, 1).setValue(u.recommendation);
        sh.getRange(u.rowNo, llmCols.summary, 1, 1).setValue(u.summary);
        sh.getRange(u.rowNo, llmCols.reasons, 1, 1).setValue(u.reasons);
      }
    }

    batchStart = batchEnd;
  }
}

function raw_findHeaderIndex_(headerValues, names) {
  const headers = Array.isArray(headerValues) ? headerValues : [];
  const targets = (Array.isArray(names) ? names : []).map((x) => String(x || "").trim().toLowerCase().replace(/\s+/g, " "));
  if (!targets.length) return 0;

  for (let i = 0; i < headers.length; i += 1) {
    const h = String(headers[i] || "").trim().toLowerCase().replace(/\s+/g, " ");
    if (targets.includes(h)) return i + 1;
  }
  return 0;
}

function raw_ensureLlmColumns_(sheet, headerValues) {
  const sh = sheet;
  let headers = Array.isArray(headerValues) ? headerValues.slice() : [];
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");

  const findIdx = (names) => {
    const targets = names.map(norm);
    for (let i = 0; i < headers.length; i += 1) {
      if (targets.includes(norm(headers[i]))) return i + 1;
    }
    return 0;
  };

  const appendCol = (name) => {
    const col = headers.length + 1;
    sh.getRange(1, col).setValue(name);
    headers.push(name);
    return col;
  };

  let scoreCol = findIdx([RAW_LLM_SCORE_COL, "llm_score"]);
  if (!scoreCol) scoreCol = appendCol(RAW_LLM_SCORE_COL);

  let recCol = findIdx([RAW_LLM_REC_COL, "llm_recommendation", "publish_recommendation"]);
  if (!recCol) recCol = appendCol(RAW_LLM_REC_COL);

  let summaryCol = findIdx([RAW_LLM_SUMMARY_COL, "llm_summary"]);
  if (!summaryCol) summaryCol = appendCol(RAW_LLM_SUMMARY_COL);

  let reasonsCol = findIdx([RAW_LLM_REASONS_COL, "llm_reasons", "score_reasons"]);
  if (!reasonsCol) reasonsCol = appendCol(RAW_LLM_REASONS_COL);

  return {
    score: scoreCol,
    recommendation: recCol,
    summary: summaryCol,
    reasons: reasonsCol
  };
}

function ui_getRawArticlesLlmRankCache_v1() {
  try {
    const sheetPayload = raw_readLlmRankSheet_();
    if (sheetPayload) {
      return {
        ok: true,
        results: sheetPayload.results,
        meta: sheetPayload.meta
      };
    }

    const raw = PropertiesService.getScriptProperties().getProperty(RAW_LLM_RANK_CACHE_KEY);
    if (!raw) return { ok: true, results: [], meta: null };
    const parsed = JSON.parse(raw);
    return {
      ok: true,
      results: Array.isArray(parsed?.results) ? parsed.results : [],
      meta: parsed?.meta || null
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function ui_clearRawArticlesLlmRankCache_v1() {
  raw_clearLlmRankSheets_();
  PropertiesService.getScriptProperties().deleteProperty(RAW_LLM_RANK_CACHE_KEY);
  return { ok: true };
}

function estimateTokensFromChars_(chars) {
  const n = Number(chars || 0);
  if (!Number.isFinite(n) || n <= 0) return 0;
  return Math.max(1, Math.round(n / 4));
}

function raw_saveLlmRankCache_(payload) {
  const safe = payload || {};
  const serialized = JSON.stringify({
    results: Array.isArray(safe.results) ? safe.results : [],
    meta: safe.meta || null
  });
  try {
    PropertiesService.getScriptProperties().setProperty(RAW_LLM_RANK_CACHE_KEY, serialized);
  } catch (err) {
    // Large ranking payloads can exceed Script Properties size limits.
    // Sheet persistence is the source of truth and supports larger volumes.
  }
  raw_writeLlmRankSheet_(safe);
}

function raw_getLlmRankProgress_() {
  const sheetPayload = raw_readLlmRankProgressSheet_();
  if (sheetPayload) return sheetPayload;

  const raw = PropertiesService.getScriptProperties().getProperty(RAW_LLM_RANK_PROGRESS_KEY);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (err) {
    return null;
  }
}

function raw_setLlmRankProgress_legacy_(payload) {
  const safe = payload || {};
  const progressPayload = {
    prompt: safe.prompt || "",
    topN: Number(safe.topN || 0),
    fetchText: safe.fetchText === true,
    sectorBy: raw_normalizeSectorBy_(safe.sectorBy),
    sectorCursor: Number(safe.sectorCursor || 0),
    nextIndex: Number(safe.nextIndex || 0),
    promptChars: Number(safe.promptChars || 0),
    scored: Array.isArray(safe.scored) ? safe.scored : [],
    errors: Array.isArray(safe.errors) ? safe.errors.slice(0, 50) : []
  };

  raw_writeLlmRankProgressSheet_(progressPayload);

  const serialized = JSON.stringify(Object.assign({}, progressPayload, {
    scored: []
  }));
  try {
    PropertiesService.getScriptProperties().setProperty(RAW_LLM_RANK_PROGRESS_KEY, serialized);
  } catch (err) {
    // Best-effort only. Sheet persistence is the source of truth.
  }
}

function raw_clearLlmRankProgress_() {
  raw_clearLlmRankProgressSheet_();
  PropertiesService.getScriptProperties().deleteProperty(RAW_LLM_RANK_PROGRESS_KEY);
}

function raw_getOrCreateSheet_(name) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function raw_clearLlmRankSheets_() {
  const ss = getSpreadsheet_();
  const cacheSheet = ss.getSheetByName(RAW_LLM_RANK_SHEET);
  if (cacheSheet) cacheSheet.clearContents();
  const metaSheet = ss.getSheetByName(RAW_LLM_RANK_META_SHEET);
  if (metaSheet) metaSheet.clearContents();
  raw_clearLlmRankProgressSheet_();
}

function raw_clearLlmRankProgressSheet_() {
  const ss = getSpreadsheet_();
  const progressSheet = ss.getSheetByName(RAW_LLM_RANK_PROGRESS_SHEET);
  if (progressSheet) progressSheet.clearContents();
}

function raw_writeLlmRankProgressSheet_legacy_(payload) {
  const safe = payload || {};
  const scored = Array.isArray(safe.scored) ? safe.scored : [];

  const progressSheet = raw_getOrCreateSheet_(RAW_LLM_RANK_PROGRESS_SHEET);
  progressSheet.clearContents();

  const headers = [
    "prompt",
    "topN",
    "fetchText",
    "sectorBy",
    "sectorCursor",
    "nextIndex",
    "promptChars",
    "errors_json"
  ];
  progressSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  progressSheet.getRange(2, 1, 1, headers.length).setValues([[
    String(safe.prompt || ""),
    Number(safe.topN || 0),
    safe.fetchText === true,
    raw_normalizeSectorBy_(safe.sectorBy),
    Number(safe.sectorCursor || 0),
    Number(safe.nextIndex || 0),
    Number(safe.promptChars || 0),
    JSON.stringify(Array.isArray(safe.errors) ? safe.errors.slice(0, 50) : [])
  ]]);

  const scoredHeaders = ["key", "title", "url", "theme", "poi", "row_index", "llm_json"];
  progressSheet.getRange(4, 1, 1, scoredHeaders.length).setValues([scoredHeaders]);
  if (scored.length) {
    const scoredRows = scored.map((item) => ([
      item?.key || "",
      item?.title || "",
      item?.url || "",
      item?.theme || "",
      item?.poi || "",
      Number(item?.row_index || 0),
      JSON.stringify(item?.llm || {})
    ]));
    progressSheet.getRange(5, 1, scoredRows.length, scoredHeaders.length).setValues(scoredRows);
  }
}

function raw_readLlmRankProgressSheet_() {
  const ss = getSpreadsheet_();
  const progressSheet = ss.getSheetByName(RAW_LLM_RANK_PROGRESS_SHEET);
  if (!progressSheet || progressSheet.getLastRow() < 2) return null;

  const metaValues = progressSheet.getRange(2, 1, 1, 8).getValues()[0] || [];
  const prompt = String(metaValues[0] || "");
  if (!prompt) return null;

  let errors = [];
  const errorsRaw = String(metaValues[7] || "").trim();
  if (errorsRaw) {
    try {
      const parsed = JSON.parse(errorsRaw);
      errors = Array.isArray(parsed) ? parsed : [];
    } catch (err) {
      errors = [];
    }
  }

  const scored = [];
  if (progressSheet.getLastRow() >= 5) {
    const scoredRows = progressSheet.getRange(5, 1, progressSheet.getLastRow() - 4, 7).getValues();
    scoredRows.forEach((row) => {
      const key = String(row[0] || "").trim();
      const llmRaw = String(row[6] || "").trim();
      if (!key && !llmRaw) return;

      let llm = {};
      if (llmRaw) {
        try {
          llm = JSON.parse(llmRaw);
        } catch (err) {
          llm = {};
        }
      }

      scored.push({
        key,
        title: String(row[1] || ""),
        url: String(row[2] || ""),
        theme: String(row[3] || ""),
        poi: String(row[4] || ""),
        row_index: Number(row[5] || 0),
        llm
      });
    });
  }

  return {
    prompt,
    topN: Number(metaValues[1] || 0),
    fetchText: metaValues[2] === true || String(metaValues[2]).toLowerCase() === "true",
    sectorBy: raw_normalizeSectorBy_(metaValues[3]),
    sectorCursor: Number(metaValues[4] || 0),
    nextIndex: Number(metaValues[5] || 0),
    promptChars: Number(metaValues[6] || 0),
    scored,
    errors
  };
}

function raw_loadRowsForLlmScoring_() {
  try {
    const ss = getSpreadsheet_();
    const sheetName = (typeof getRawArticlesSheetName_ === "function") ? getRawArticlesSheetName_() : "Raw Articles";
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: `Sheet not found: "${sheetName}"` };

    const lastRow = sh.getLastRow();
    const lastCol = Math.max(1, sh.getLastColumn());
    if (lastRow < 2 || lastCol < 1) {
      return { ok: true, sheet: sheetName, rows: [] };
    }

    const headerValues = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map((v) => String(v || "").trim());
    const idx = {
      title: raw_findHeaderIndex_(headerValues, ["title"]) - 1,
      link: raw_findHeaderIndex_(headerValues, ["link", "url"]) - 1,
      date: raw_findHeaderIndex_(headerValues, ["date", "published", "published date"]) - 1,
      source: raw_findHeaderIndex_(headerValues, ["source"]) - 1,
      theme: raw_findHeaderIndex_(headerValues, ["theme"]) - 1,
      poi: raw_findHeaderIndex_(headerValues, ["point of interest", "poi", "point_of_interest"]) - 1,
      keywords: raw_findHeaderIndex_(headerValues, ["matching keywords", "keywords", "matching_keyword"]) - 1,
      llmScore: raw_findHeaderIndex_(headerValues, ["llm score", "llm_score"]) - 1,
      llmRecommendation: raw_findHeaderIndex_(headerValues, ["llm recommendation", "llm_recommendation", "publish recommendation", "publish_recommendation"]) - 1,
      llmSummary: raw_findHeaderIndex_(headerValues, ["llm summary", "llm_summary"]) - 1,
      llmReasons: raw_findHeaderIndex_(headerValues, ["llm reasons", "llm_reasons", "score reasons", "score_reasons"]) - 1
    };

    const body = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    const rows = [];

    body.forEach((r, idxRow) => {
      const rowNo = idxRow + 2;
      const title = (idx.title >= 0) ? String(r[idx.title] || "").trim() : "";
      const link = (idx.link >= 0) ? String(r[idx.link] || "").trim() : "";
      if (!title && !link) return;

      const llmScoreRaw = (idx.llmScore >= 0) ? Number(r[idx.llmScore]) : NaN;
      const llmReasons = (idx.llmReasons >= 0 ? String(r[idx.llmReasons] || "") : "")
        .split(/[|\nâ€¢;]/g)
        .map((x) => String(x || "").trim())
        .filter(Boolean);

      rows.push({
        id: rowNo,
        rowNo,
        title,
        link,
        url: link,
        date: (idx.date >= 0) ? String(r[idx.date] || "").trim() : "",
        dateDisplay: (idx.date >= 0) ? String(r[idx.date] || "").trim() : "",
        source: (idx.source >= 0) ? String(r[idx.source] || "").trim() : "",
        theme: (idx.theme >= 0) ? String(r[idx.theme] || "").trim() : "",
        poi: (idx.poi >= 0) ? String(r[idx.poi] || "").trim() : "",
        keywords: (idx.keywords >= 0) ? String(r[idx.keywords] || "").trim() : "",
        llmScore: Number.isFinite(llmScoreRaw) ? llmScoreRaw : null,
        llmRecommendation: (idx.llmRecommendation >= 0) ? String(r[idx.llmRecommendation] || "").trim() : "",
        llmSummary: (idx.llmSummary >= 0) ? String(r[idx.llmSummary] || "").trim() : "",
        llmReasons
      });
    });

    return { ok: true, sheet: sheetName, rows };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function raw_prepareLlmSheetWriteContext_() {
  const ss = getSpreadsheet_();
  const sheetName = (typeof getRawArticlesSheetName_ === "function") ? getRawArticlesSheetName_() : "Raw Articles";
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return null;

  const lastCol = Math.max(1, sh.getLastColumn());
  const headerValues = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map((v) => String(v || "").trim());
  const llmCols = raw_ensureLlmColumns_(sh, headerValues);
  return { sheet: sh, llmCols };
}

function raw_writeScoredLlmToRawSheet_(scoredItems, options) {
  const items = Array.isArray(scoredItems) ? scoredItems : [];
  if (!items.length) return;

  const writeContext = options?.writeContext || raw_prepareLlmSheetWriteContext_();
  if (!writeContext || !writeContext.sheet || !writeContext.llmCols) return;

  const sh = writeContext.sheet;
  const llmCols = writeContext.llmCols;
  const updateByRow = new Map();

  items.forEach((item) => {
    const llm = item?.llm || {};
    const explicitRowNo = Number(item?.rowNo || item?.id);
    const fallbackRowIndex = Number(item?.row_index);
    const rowNo = Number.isFinite(explicitRowNo) && explicitRowNo >= 2
      ? explicitRowNo
      : (Number.isFinite(fallbackRowIndex) && fallbackRowIndex >= 0 ? fallbackRowIndex + 2 : 0);
    if (!rowNo) return;

    const reasons = Array.isArray(llm.score_reasons)
      ? llm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean).join(" | ")
      : "";
    const scoreNum = Number(llm.final_score);
    const recommendationNorm = raw_normalizePublishRecommendation_(llm.publish_recommendation || llm.recommendation);
    const summary = String(llm.summary || "").trim();

    updateByRow.set(rowNo, {
      rowNo,
      score: Number.isFinite(scoreNum) ? scoreNum : "",
      recommendation: recommendationNorm || "skip",
      summary,
      reasons: reasons || "Insufficient structured reasons returned; review summary."
    });
  });

  const updates = Array.from(updateByRow.values()).sort((a, b) => a.rowNo - b.rowNo);
  if (!updates.length) return;

  const colOrder = [llmCols.score, llmCols.recommendation, llmCols.summary, llmCols.reasons];
  const minCol = Math.min(...colOrder);
  const maxCol = Math.max(...colOrder);
  const colsAreContiguous = (maxCol - minCol + 1) === 4;

  let batchStart = 0;
  while (batchStart < updates.length) {
    let batchEnd = batchStart + 1;
    if (colsAreContiguous) {
      while (batchEnd < updates.length && updates[batchEnd].rowNo === updates[batchEnd - 1].rowNo + 1) {
        batchEnd += 1;
      }
    }

    const batchLen = batchEnd - batchStart;
    const firstRow = updates[batchStart].rowNo;

    if (colsAreContiguous) {
      const values = [];
      for (let i = batchStart; i < batchEnd; i += 1) {
        const u = updates[i];
        const rowVals = new Array(4).fill("");
        rowVals[llmCols.score - minCol] = u.score;
        rowVals[llmCols.recommendation - minCol] = u.recommendation;
        rowVals[llmCols.summary - minCol] = u.summary;
        rowVals[llmCols.reasons - minCol] = u.reasons;
        values.push(rowVals);
      }
      sh.getRange(firstRow, minCol, batchLen, 4).setValues(values);
    } else {
      for (let i = batchStart; i < batchEnd; i += 1) {
        const u = updates[i];
        sh.getRange(u.rowNo, llmCols.score, 1, 1).setValue(u.score);
        sh.getRange(u.rowNo, llmCols.recommendation, 1, 1).setValue(u.recommendation);
        sh.getRange(u.rowNo, llmCols.summary, 1, 1).setValue(u.summary);
        sh.getRange(u.rowNo, llmCols.reasons, 1, 1).setValue(u.reasons);
      }
    }

    batchStart = batchEnd;
  }
}

function raw_setLlmRankProgress_(payload) {
  const safe = payload || {};
  const progressPayload = {
    prompt: safe.prompt || "",
    topN: Number(safe.topN || 0),
    fetchText: safe.fetchText === true,
    sectorBy: raw_normalizeSectorBy_(safe.sectorBy),
    sectorCursor: Number(safe.sectorCursor || 0),
    nextIndex: Number(safe.nextIndex || 0),
    promptChars: Number(safe.promptChars || 0),
    errors: Array.isArray(safe.errors) ? safe.errors.slice(0, 50) : []
  };

  raw_writeLlmRankProgressSheet_(progressPayload);

  try {
    PropertiesService.getScriptProperties().setProperty(RAW_LLM_RANK_PROGRESS_KEY, JSON.stringify(progressPayload));
  } catch (err) {
    // Best-effort only. Sheet persistence is the source of truth.
  }
}

function raw_writeLlmRankProgressSheet_(payload) {
  const safe = payload || {};
  const progressSheet = raw_getOrCreateSheet_(RAW_LLM_RANK_PROGRESS_SHEET);
  progressSheet.clearContents();

  const headers = [
    "prompt",
    "topN",
    "fetchText",
    "sectorBy",
    "sectorCursor",
    "nextIndex",
    "promptChars",
    "errors_json"
  ];
  progressSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  progressSheet.getRange(2, 1, 1, headers.length).setValues([[
    String(safe.prompt || ""),
    Number(safe.topN || 0),
    safe.fetchText === true,
    raw_normalizeSectorBy_(safe.sectorBy),
    Number(safe.sectorCursor || 0),
    Number(safe.nextIndex || 0),
    Number(safe.promptChars || 0),
    JSON.stringify(Array.isArray(safe.errors) ? safe.errors.slice(0, 50) : [])
  ]]);
}

function raw_readLlmRankProgressSheet_legacy_() {
  const ss = getSpreadsheet_();
  const progressSheet = ss.getSheetByName(RAW_LLM_RANK_PROGRESS_SHEET);
  if (!progressSheet || progressSheet.getLastRow() < 2) return null;

  const metaValues = progressSheet.getRange(2, 1, 1, 8).getValues()[0] || [];
  const prompt = String(metaValues[0] || "");
  if (!prompt) return null;

  let errors = [];
  const errorsRaw = String(metaValues[7] || "").trim();
  if (errorsRaw) {
    try {
      const parsed = JSON.parse(errorsRaw);
      errors = Array.isArray(parsed) ? parsed : [];
    } catch (err) {
      errors = [];
    }
  }

  return {
    prompt,
    topN: Number(metaValues[1] || 0),
    fetchText: metaValues[2] === true || String(metaValues[2]).toLowerCase() === "true",
    sectorBy: raw_normalizeSectorBy_(metaValues[3]),
    sectorCursor: Number(metaValues[4] || 0),
    nextIndex: Number(metaValues[5] || 0),
    promptChars: Number(metaValues[6] || 0),
    scored: [],
    errors
  };
}

function ui_runRawArticlesLlmRank_v2(payload) {
  try {
    const prompt = String(payload?.prompt || "").trim();
    if (!prompt) return { ok: false, message: "Missing prompt." };

    const topN = 0;
    const fetchText = payload?.fetchText === true;
    const scoreFetchText = fetchText;
    const sectorBy = raw_normalizeSectorBy_(payload?.sectorBy);
    const onlyMissingLlm = payload?.onlyMissingLlm === true;
    const phaseMs = { loadRows: 0, buildPrompts: 0, ai: 0, write: 0, total: 0 };

    const loadStartedAt = Date.now();
    const raw = raw_loadRowsForLlmScoring_();
    if (!raw || raw.ok !== true) {
      return { ok: false, message: raw?.message || "Failed to load raw articles." };
    }
    const rows = Array.isArray(raw.rows) ? raw.rows : [];
    const writeContext = raw_prepareLlmSheetWriteContext_();
    if (!writeContext && rows.length) {
      return { ok: false, message: "Failed to open Raw Articles sheet for LLM writes." };
    }

    const existingCachePayload = raw_readLlmRankSheet_();
    const existingResults = Array.isArray(existingCachePayload?.results) ? existingCachePayload.results : [];
    const scoredByLink = new Map();
    existingResults.forEach((item) => {
      const linkNorm = normalizeLink_(item?.url || item?.link);
      if (linkNorm) scoredByLink.set(linkNorm, item);
    });
    phaseMs.loadRows = Date.now() - loadStartedAt;

    const pendingRows = [];
  const scored = [];
    const scoredKeys = new Set();
    const pushScored = (item) => {
      const rowNo = Number(item?.rowNo);
      const keyBase = Number.isFinite(rowNo) && rowNo >= 2 ? `row:${rowNo}` : `key:${String(item?.key || "")}`;
      if (scoredKeys.has(keyBase)) return;
      scoredKeys.add(keyBase);
      scored.push(item);
    };

    rows.forEach((row) => {
      const sheetScoreRaw = Number(row?.llmScore);
      const sheetRecRaw = String(row?.llmRecommendation || "").trim();
      const sheetSummaryRaw = String(row?.llmSummary || "").trim();
      const sheetReasonsRaw = Array.isArray(row?.llmReasons)
        ? row.llmReasons.map((x) => String(x || "").trim()).filter(Boolean)
        : String(row?.llmReasons || "")
            .split(/[|\nâ€¢;]/g)
            .map((x) => String(x || "").trim())
            .filter(Boolean);
      const sheetHasAllOutputs = Number.isFinite(sheetScoreRaw)
        && sheetRecRaw.length > 0
        && sheetSummaryRaw.length > 0
        && sheetReasonsRaw.length > 0;

      if (sheetHasAllOutputs) {
        pushScored({
          key: row.link || row.title,
          title: String(row?.title || ""),
          url: String(row?.link || row?.url || ""),
          theme: String(row?.theme || ""),
          poi: String(row?.poi || ""),
          llm: raw_normalizeScoredLlmPayload_({
            final_score: sheetScoreRaw,
            publish_recommendation: sheetRecRaw,
            summary: sheetSummaryRaw,
            score_reasons: sheetReasonsRaw
          }, {
            summary: raw_buildFallbackSummary_(row, row)
          }),
          rowNo: row.rowNo
        });
        return;
      }

      if (onlyMissingLlm) {
        pendingRows.push({ row, rowNo: row.rowNo, sector: raw_getRowSectorKey_(row, sectorBy) });
        return;
      }

      const linkNorm = normalizeLink_(row?.link || row?.url);
      const cached = (linkNorm && scoredByLink.get(linkNorm)) || null;
      const cachedLlm = cached?.llm || {};
      const cachedHasScore = Number.isFinite(Number(cachedLlm?.final_score));
      const cachedHasRec = String(cachedLlm?.publish_recommendation || cachedLlm?.recommendation || "").trim().length > 0;
      const cachedHasSummary = String(cachedLlm?.summary || "").trim().length > 0;
      const cachedHasReasons = Array.isArray(cachedLlm?.score_reasons)
        ? cachedLlm.score_reasons.map((x) => String(x || "").trim()).filter(Boolean).length > 0
        : false;

      if (cached && cachedHasScore && cachedHasRec && cachedHasSummary && cachedHasReasons) {
        pushScored({
          key: row.link || row.title,
          title: String(cached?.title || row?.title || ""),
          url: String(cached?.url || row?.link || ""),
          theme: String(cached?.theme || row?.theme || ""),
          poi: String(cached?.poi || row?.poi || ""),
          llm: cached?.llm || {},
          rowNo: row.rowNo
        });
      } else {
        pendingRows.push({ row, rowNo: row.rowNo, sector: raw_getRowSectorKey_(row, sectorBy) });
      }
    });

    const startedAt = Date.now();
    const rawBudgetMs = Number(payload?.timeBudgetMs || 0);
    const effectiveTimeBudgetMs = Number.isFinite(rawBudgetMs) && rawBudgetMs > 0
      ? Math.max(10000, Math.min(rawBudgetMs, RAW_LLM_RANK_TIME_BUDGET_MS))
      : RAW_LLM_RANK_TIME_BUDGET_MS;
    const stopScoringAtMs = Math.max(10000, effectiveTimeBudgetMs - RAW_LLM_RANK_SAFETY_MARGIN_MS);
    const errors = [];
    const scoredThisRun = [];
    const progress = raw_getLlmRankProgress_();
    const sameJob = progress &&
      progress.prompt === prompt &&
      progress.topN === topN &&
      progress.fetchText === fetchText &&
      raw_normalizeSectorBy_(progress.sectorBy) === sectorBy;

    if (!sameJob && progress) {
      raw_clearLlmRankProgress_();
    }

    let promptChars = sameJob ? Number(progress?.promptChars || 0) : 0;
    const sectors = new Map();
    pendingRows.forEach((entry) => {
      const key = String(entry?.sector || "Unspecified");
      if (!sectors.has(key)) sectors.set(key, []);
      sectors.get(key).push(entry);
    });
    const sectorOrder = Array.from(sectors.keys()).sort((a, b) => a.localeCompare(b));

    let sectorCursor = 0;
    let nextIndex = 0;
    const parallelBatchSize = Math.max(1, RAW_LLM_PARALLEL_BATCH_SIZE || 8);

    const flushScoredThisRun = () => {
      if (!scoredThisRun.length) return;
      const writeStartedAt = Date.now();
      raw_writeScoredLlmToRawSheet_(scoredThisRun, { writeContext });
      phaseMs.write += Date.now() - writeStartedAt;
    };

    while (sectorCursor < sectorOrder.length) {
      const currentSector = sectorOrder[sectorCursor] || "Unspecified";
      const sectorRows = sectors.get(currentSector) || [];
      if (nextIndex >= sectorRows.length) {
        sectorCursor += 1;
        nextIndex = 0;
        continue;
      }

      for (let i = nextIndex; i < sectorRows.length;) {
        if (Date.now() - startedAt > stopScoringAtMs) {
          nextIndex = i;
          break;
        }

        const batchEntries = [];
        const batchArticles = [];
        const batchPrompts = [];
        const targetEnd = Math.min(i + parallelBatchSize, sectorRows.length);
        const buildStartedAt = Date.now();

        for (let b = i; b < targetEnd; b += 1) {
          if (Date.now() - startedAt > stopScoringAtMs) break;
          const entry = sectorRows[b] || {};
          const row = entry.row || {};
          const article = raw_buildLlmArticle_(row, scoreFetchText);
          const llmPrompt = raw_buildLlmScorePrompt_(prompt, article);
          promptChars += llmPrompt.length;
          batchEntries.push(entry);
          batchArticles.push(article);
          batchPrompts.push(llmPrompt);
        }
        phaseMs.buildPrompts += Date.now() - buildStartedAt;

        if (!batchEntries.length) {
          nextIndex = i;
          break;
        }

        let batchResults;
        const aiStartedAt = Date.now();
        try {
          batchResults = aiGenerateJsonBatch_(batchPrompts, {
            model: getAiModel_(getAiProvider_(), null),
            maxOutputTokens: 1200,
            responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
          });
        } catch (err) {
          errors.push(`[${currentSector}] Parallel batch scoring failed: ${String(err?.message || err)}`);
          batchResults = batchPrompts.map(() => ({ ok: false, text: null, error: String(err?.message || err) }));
        } finally {
          phaseMs.ai += Date.now() - aiStartedAt;
        }

        const retryIndices = [];
        const retryArticles = [];
        const retryPrompts = [];
        const parsedResults = new Array(batchEntries.length);

        for (let r = 0; r < batchEntries.length; r += 1) {
          const res = batchResults[r] || {};
          let parsed = null;
          if (res.ok && res.text) parsed = safeParseJsonObject_(res.text);
          if (!parsed && res.error) {
            errors.push(`[${currentSector}] First-pass scoring failed: ${res.error}`);
          }

          if (!parsed && !scoreFetchText && (Date.now() - startedAt) <= stopScoringAtMs) {
            const retryBuildStartedAt = Date.now();
            const entry = batchEntries[r];
            const row = entry.row || {};
            const retryArticle = raw_buildLlmArticle_(row, true);
            const retryPrompt = raw_buildLlmScorePrompt_(prompt, retryArticle);
            phaseMs.buildPrompts += Date.now() - retryBuildStartedAt;
            promptChars += retryPrompt.length;
            retryIndices.push(r);
            retryArticles.push(retryArticle);
            retryPrompts.push(retryPrompt);
          } else {
            parsedResults[r] = parsed;
          }
        }

        if (retryPrompts.length > 0 && (Date.now() - startedAt) <= stopScoringAtMs) {
          let retryResults;
          const retryAiStartedAt = Date.now();
          try {
            retryResults = aiGenerateJsonBatch_(retryPrompts, {
              model: getAiModel_(getAiProvider_(), null),
              maxOutputTokens: 1200,
              responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
            });
          } catch (err) {
            errors.push(`[${currentSector}] Parallel retry scoring failed: ${String(err?.message || err)}`);
            retryResults = retryPrompts.map(() => ({ ok: false, text: null, error: String(err?.message || err) }));
          } finally {
            phaseMs.ai += Date.now() - retryAiStartedAt;
          }

          for (let ri = 0; ri < retryIndices.length; ri += 1) {
            const origIdx = retryIndices[ri];
            const res = retryResults[ri] || {};
            let parsed = null;
            if (res.ok && res.text) parsed = safeParseJsonObject_(res.text);
            if (!parsed && res.error) {
              errors.push(`[${currentSector}] Retry scoring failed: ${res.error}`);
            }
            if (parsed) {
              parsedResults[origIdx] = parsed;
              batchArticles[origIdx] = retryArticles[ri];
            }
          }
        }

        for (let f = 0; f < batchEntries.length; f += 1) {
          const entry = batchEntries[f];
          const row = entry.row || {};
          const article = batchArticles[f];
          let parsed = parsedResults[f];

          if (!parsed) {
            errors.push(`[${currentSector}] No JSON parsed for: ${article.url || article.title}`);
            parsed = {
              final_score: 0,
              publish_recommendation: "skip",
              summary: raw_buildFallbackSummary_(article, row),
              score_reasons: ["LLM output unavailable; defaulted to skip. Please review manually."]
            };
          }

          const llm = raw_normalizeScoredLlmPayload_(parsed, {
            summary: raw_buildFallbackSummary_(article, row)
          });

          const scoredItem = {
            key: row.link || row.title,
            title: article.title,
            url: article.url,
            theme: article.theme,
            poi: article.poi,
            llm,
            rowNo: Number(entry.rowNo || row.rowNo || 0),
            row_index: Math.max(0, Number(entry.rowNo || row.rowNo || 2) - 2)
          };
          pushScored(scoredItem);
          scoredThisRun.push(scoredItem);
        }

        i += batchEntries.length;
        nextIndex = i;
      }

      if (Date.now() - startedAt > stopScoringAtMs) break;

      if (nextIndex >= sectorRows.length) {
        sectorCursor += 1;
        nextIndex = 0;
      }
    }

    phaseMs.total = Date.now() - loadStartedAt;

    if (sectorCursor < sectorOrder.length) {
      const currentSector = sectorOrder[sectorCursor] || "Unspecified";
      try {
        flushScoredThisRun();
      } catch (err) {
        errors.push(`Sheet write warning: ${String(err?.message || err)}`);
      }

      phaseMs.total = Date.now() - loadStartedAt;
      const meta = {
        prompt,
        requested_top_n: topN || null,
        sector_by: sectorBy,
        sector_current: currentSector,
        sector_cursor: sectorCursor,
        sector_total: sectorOrder.length,
        sector_pending_rows: (sectors.get(currentSector) || []).length,
        recommended_total: scored.filter((item) => isLlmRecommended_(item?.llm || {})).length,
        scored_total: scored.length,
        total_rows: rows.length,
        pending_rows: pendingRows.length,
        next_index: nextIndex,
        prompt_chars_total: promptChars,
        tokens_estimate: estimateTokensFromChars_(promptChars),
        source: "Raw Articles",
        savedAt: new Date().toISOString(),
        phaseMs: Object.assign({}, phaseMs)
      };

      raw_setLlmRankProgress_({
        prompt,
        topN,
        fetchText,
        sectorBy,
        sectorCursor,
        nextIndex,
        promptChars,
        errors: errors.slice(0, 50)
      });

      return {
        ok: true,
        status: "in_progress",
        meta,
        results: [],
        errors
      };
    }

    const recommendedCandidates = scored
      .filter((item) => isLlmRecommended_(item?.llm || {}))
      .sort((a, b) => (Number(b?.llm?.final_score || 0) - Number(a?.llm?.final_score || 0)));

    const results = recommendedCandidates.map((item) => ({
      key: item?.key || "",
      title: item?.title || "",
      url: item?.url || "",
      theme: item?.theme || "",
      poi: item?.poi || "",
      llm: item?.llm || {}
    }));

    try {
      flushScoredThisRun();
    } catch (err) {
      errors.push(`Sheet write warning: ${String(err?.message || err)}`);
    }

    phaseMs.total = Date.now() - loadStartedAt;
    const meta = {
      prompt,
      requested_top_n: topN || null,
      sector_by: sectorBy,
      sector_total: sectorOrder.length,
      recommended_total: recommendedCandidates.length,
      scored_total: scored.length,
      scored_top_n: results.length,
      total_rows: rows.length,
      pending_rows: pendingRows.length,
      score_fetch_text: scoreFetchText,
      top_n_fetch_text: false,
      prompt_chars_total: promptChars,
      tokens_estimate: estimateTokensFromChars_(promptChars),
      source: "Raw Articles",
      savedAt: new Date().toISOString(),
      phaseMs: Object.assign({}, phaseMs)
    };

    raw_clearLlmRankProgress_();
    raw_saveLlmRankCache_({
      results,
      meta: Object.assign({}, meta, { phaseMs: JSON.stringify(phaseMs) })
    });

    return {
      ok: true,
      status: "done",
      meta,
      results,
      errors
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
}

function raw_writeLlmRankSheet_(payload) {
  const results = Array.isArray(payload?.results) ? payload.results : [];
  const meta = payload?.meta || null;

  const cacheSheet = raw_getOrCreateSheet_(RAW_LLM_RANK_SHEET);
  const headers = ["key", "title", "url", "theme", "poi", "llm_json"];
  cacheSheet.clearContents();
  cacheSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (results.length) {
    const rows = results.map((item) => ([
      item?.key || "",
      item?.title || "",
      item?.url || "",
      item?.theme || "",
      item?.poi || "",
      JSON.stringify(item?.llm || {})
    ]));
    cacheSheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }

  const metaSheet = raw_getOrCreateSheet_(RAW_LLM_RANK_META_SHEET);
  metaSheet.clearContents();
  metaSheet.getRange(1, 1, 1, 2).setValues([["key", "value"]]);
  if (meta) {
    const metaRows = Object.keys(meta).map((key) => [key, String(meta[key])]);
    if (metaRows.length) metaSheet.getRange(2, 1, metaRows.length, 2).setValues(metaRows);
  }
}

function raw_readLlmRankSheet_() {
  const ss = getSpreadsheet_();
  const cacheSheet = ss.getSheetByName(RAW_LLM_RANK_SHEET);
  if (!cacheSheet) return null;
  const lastRow = cacheSheet.getLastRow();
  const lastCol = cacheSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 4) return null;

  const values = cacheSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map((h) => String(h || "").trim());
  const idx = {
    key: headers.indexOf("key"),
    title: headers.indexOf("title"),
    url: headers.indexOf("url"),
    theme: headers.indexOf("theme"),
    poi: headers.indexOf("poi"),
    llm: headers.indexOf("llm_json")
  };

  const results = [];
  for (let i = 1; i < values.length; i += 1) {
    const row = values[i];
    const key = idx.key >= 0 ? row[idx.key] : "";
    if (!key) continue;
    const llmRaw = idx.llm >= 0 ? String(row[idx.llm] || "") : "";
    let llm = {};
    if (llmRaw) {
      try {
        llm = JSON.parse(llmRaw);
      } catch (err) {
        llm = {};
      }
    }
    results.push({
      key: String(key),
      title: idx.title >= 0 ? String(row[idx.title] || "") : "",
      url: idx.url >= 0 ? String(row[idx.url] || "") : "",
      theme: idx.theme >= 0 ? String(row[idx.theme] || "") : "",
      poi: idx.poi >= 0 ? String(row[idx.poi] || "") : "",
      llm
    });
  }

  let meta = null;
  const metaSheet = ss.getSheetByName(RAW_LLM_RANK_META_SHEET);
  if (metaSheet && metaSheet.getLastRow() >= 2) {
    const metaValues = metaSheet.getRange(1, 1, metaSheet.getLastRow(), 2).getValues();
    meta = {};
    for (let i = 1; i < metaValues.length; i += 1) {
      const key = String(metaValues[i][0] || "").trim();
      if (!key) continue;
      meta[key] = String(metaValues[i][1] || "");
    }
  }

  return { results, meta };
}

/**
 * Unified article builder for LLM prompts.
 * Extracts metadata fields from row, optionally fetches full article text.
 */
function buildLlmArticle_(row, fetchText) {
  const title = String(row?.title || "").trim();
  const url = String(row?.link || row?.url || "").trim();
  const date = String(row?.date || row?.dateDisplay || "").trim();
  const source = String(row?.source || "").trim();
  const theme = String(row?.theme || "").trim();
  const poi = String(row?.poi || "").trim();
  const extra = String(row?.keywords || row?.snippet || "").trim();

  const fallbackParts = [];
  if (theme) fallbackParts.push(`Theme: ${theme}`);
  if (poi) fallbackParts.push(`POI: ${poi}`);
  if (extra) fallbackParts.push(extra.includes(",") ? `Keywords: ${extra}` : `Snippet: ${extra}`);
  const fallbackSnippet = fallbackParts.join(" | ");

  let textSnippet = "";
  if (fetchText && url) {
    try {
      const meta = fetchArticleMeta_(url);
      const desc = String(meta?.description || "").trim();
      const text = String(meta?.text || "").trim();
      textSnippet = [desc, text].filter(Boolean).join("\n\n");
    } catch (err) {
      textSnippet = "";
    }
  }
  if (!textSnippet) textSnippet = fallbackSnippet || title;

  return { title, url, date, source, theme, poi, text: textSnippet };
}

function raw_buildLlmArticle_(row, fetchText)    { return buildLlmArticle_(row, fetchText); }

function raw_buildFallbackSummary_(article, row) {
  const articleText = String(article?.text || "").trim();
  if (articleText) return articleText.slice(0, 320);

  const keywordHint = String(row?.keywords || "").trim();
  const fallback = [
    String(row?.title || article?.title || "").trim(),
    keywordHint ? `Keywords: ${keywordHint}` : "",
    String(row?.theme || article?.theme || "").trim() ? `Theme: ${String(row?.theme || article?.theme || "").trim()}` : "",
    String(row?.poi || article?.poi || "").trim() ? `POI: ${String(row?.poi || article?.poi || "").trim()}` : ""
  ].filter(Boolean).join(" | ");

  return fallback.slice(0, 320);
}

/**
 * Unified LLM prompt assembler. guide defaults to RAW_LLM_GUIDE_TEXT.
 */
function buildLlmPrompt_(userPrompt, article, guide) {
  const clippedText = clampText_(article.text, RAW_LLM_MAX_TEXT_CHARS);
  return [
    guide || getRawLlmGuideText_(),
    "",
    `User prompt (sorting intent): ${userPrompt}`,
    "",
    "Article:",
    `Title: ${article.title}`,
    `URL: ${article.url}`,
    `Date: ${article.date}`,
    `Source: ${article.source}`,
    `Theme (preassigned): ${article.theme}`,
    `POI (preassigned): ${article.poi}`,
    `Text/snippet: ${clippedText}`
  ].join("\n");
}

function raw_buildLlmPrompt_(userPrompt, article)      { return buildLlmPrompt_(userPrompt, article); }
function raw_buildLlmScorePrompt_(userPrompt, article)  { return buildLlmPrompt_(userPrompt, article); }

function clampText_(text, maxChars) {
  const limit = Number(maxChars);
  const raw = String(text || "");
  if (!Number.isFinite(limit) || limit <= 0 || raw.length <= limit) return raw;
  return raw.slice(0, limit).trim() + "…";
}
