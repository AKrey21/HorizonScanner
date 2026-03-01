/*********************************
 * RawLlmSearch.gs — LLM-based ranking for Raw Articles
 * - Uses AIService.aiGenerateJson_()
 * - Optionally fetches article text
 *********************************/

/* ========= LLM PROMPT BUILDER =========
 * Single source of truth for all scoring prompts.
 * mode: "full" (weekly picks / raw articles) | "score_only" (minimal JSON)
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
  "THEMATIC BREADTH: MOM's horizon scan values broad coverage across workforce topics —",
  "not just AI/automation, but also areas like youth employment, migrant workers, occupational safety,",
  "hybrid/flexible work, industrial relations, aging workforce, skills & training, gender equity,",
  "gig/platform work, and disability inclusion. Articles on under-covered topics with genuine policy",
  "relevance deserve the same fair scoring as trending AI stories. Do NOT default to higher novelty",
  "scores simply because a topic is trending in the news cycle.",
  "",
  "Theme/POI labels are pre-assigned; DO NOT re-classify. Focus on scoring and recommendation only.",
  "Output MUST be valid JSON only (no markdown, no commentary). If text is missing/too short, still score and set uncertainty=\"high\".",
  "",
  "GATES (gate_pass must be true for publish/maybe):",
  "1) topic_relevance >= 2 (0=unrelated, 1=tangential, 2=clearly relevant, 3=strongly central)",
  "2) not primarily unrelated politics, celebrity gossip, stock/earnings-only, or generic self-help",
  "3) has at least ONE of: actionable lever, credible evidence, genuine insight, or clear policy implication",
  "4) if AI-related, must include concrete workforce/workplace/policy implications (not just product hype)",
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

// Assembled prompts (backward-compatible constants)
const WEEKLY_PICKS_LLM_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_FULL_WRITING_RULES + LLM_FULL_SCHEMA;
const RAW_LLM_GUIDE_TEXT          = WEEKLY_PICKS_LLM_GUIDE_TEXT; // identical prompt
const RAW_LLM_SCORE_ONLY_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_SCORE_ONLY_SCHEMA;

const RAW_LLM_MAX_TEXT_CHARS = 6000;
const RAW_LLM_SCORE_MAX_TEXT_CHARS = 1200;
const RAW_LLM_RANK_CACHE_KEY = "RAW_LLM_RANK_CACHE_V1";
const RAW_LLM_RANK_PROGRESS_KEY = "RAW_LLM_RANK_PROGRESS_V1";
const RAW_LLM_RANK_TIME_BUDGET_MS = 250000;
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
    recommendation: { type: "string" },
    article_type: { type: "string" },
    summary: { type: "string" },
    score_reasons: {
      type: "array",
      items: { type: "string" }
    }
  },
  required: ["final_score", "article_type", "summary", "score_reasons"]
};

function raw_isLlmRecommended_(llm) {
  return isLlmRecommended_(llm);
}


/* ========= Diversity caps =========
 * Prevents any single theme/POI/source from dominating recommendations.
 * Input must be pre-sorted by score descending.
 * Returns a new array with capped results while preserving score order.
 */
function raw_applyDiversityCaps_(items, opts) {
  const capTheme  = (opts && opts.capPerTheme)  || DIVERSITY_CAP_PER_THEME  || 999;
  const capPoi    = (opts && opts.capPerPOI)     || DIVERSITY_CAP_PER_POI    || 999;
  const capSource = (opts && opts.capPerSource)  || DIVERSITY_CAP_PER_SOURCE || 999;

  const cTheme  = {};
  const cPoi    = {};
  const cSource = {};
  const out     = [];

  for (const item of items) {
    const theme  = String(item.theme  || "").trim();
    const poi    = String(item.poi    || "").trim();
    const source = String((item.llm && item.llm.source) || item.source || "").trim();

    if (theme  && (cTheme[theme]   || 0) >= capTheme)  continue;
    if (poi    && (cPoi[poi]       || 0) >= capPoi)    continue;
    if (source && (cSource[source] || 0) >= capSource) continue;

    out.push(item);
    if (theme)  cTheme[theme]   = (cTheme[theme]   || 0) + 1;
    if (poi)    cPoi[poi]       = (cPoi[poi]       || 0) + 1;
    if (source) cSource[source] = (cSource[source] || 0) + 1;
  }

  return out;
}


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

function ui_runWeeklyPicksLlmRank_v1(payload) {
  try {
    const prompt = String(payload?.prompt || "").trim();
    if (!prompt) return { ok: false, message: "Missing prompt." };

    const rows = Array.isArray(payload?.rows) ? payload.rows : [];
    const maxRows = Math.max(1, Math.min(60, Number(payload?.maxRows || rows.length || 20)));
    const fetchText = payload?.fetchText === true;

    const results = [];
    const errors = [];
    const target = rows.slice(0, maxRows);
    let promptChars = 0;

    target.forEach((row) => {
      try {
        const article = weekly_buildLlmArticle_(row, fetchText);
        const llmPrompt = weekly_buildLlmPrompt_(prompt, article);
        promptChars += llmPrompt.length;
        const responseText = aiGenerateJson_(llmPrompt, { maxOutputTokens: 1200 });
        const parsed = feeds_safeParseJsonObject_(responseText);
        if (!parsed) {
          errors.push(`No JSON parsed for: ${article.url || article.title}`);
          return;
        }

        const finalScore = Number(parsed.final_score);
        const llm = Object.assign({}, parsed, {
          final_score: Number.isFinite(finalScore) ? finalScore : 0
        });

        results.push({
          key: row.key,
          title: article.title,
          url: article.url,
          llm
        });
      } catch (err) {
        errors.push(String(err?.message || err));
      }
    });

    return {
      ok: true,
      meta: {
        prompt,
        requested: target.length,
        scored: results.length,
        prompt_chars_total: promptChars,
        tokens_estimate: estimateTokensFromChars_(promptChars)
      },
      results,
      errors
    };
  } catch (err) {
    return { ok: false, message: err?.message || String(err) };
  }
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

    const raw = ui_getRawArticles_bootstrap_v1();
    if (!raw || raw.ok !== true) {
      return { ok: false, message: raw?.message || "Failed to load raw articles." };
    }
    const rows = Array.isArray(raw.rows) ? raw.rows : [];

    const existingCachePayload = raw_readLlmRankSheet_();
    const existingResults = Array.isArray(existingCachePayload?.results) ? existingCachePayload.results : [];
    const scoredByLink = new Map();
    existingResults.forEach((item) => {
      const linkNorm = feeds_normalizeLink_(item?.url || item?.link);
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

      const linkNorm = feeds_normalizeLink_(row?.link || row?.url);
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

    while (sectorCursor < sectorOrder.length) {
      const currentSector = sectorOrder[sectorCursor] || "Unspecified";
      const sectorRows = sectors.get(currentSector) || [];
      if (nextIndex >= sectorRows.length) {
        sectorCursor += 1;
        nextIndex = 0;
        continue;
      }

      for (let i = nextIndex; i < sectorRows.length; i += 1) {
        if (Date.now() - startedAt > effectiveTimeBudgetMs) {
          nextIndex = i;
          break;
        }

        const entry = sectorRows[i] || {};
        const row = entry.row || {};
        let article = raw_buildLlmArticle_(row, scoreFetchText);
        let parsed = null;

        try {
          const llmPrompt = raw_buildLlmScorePrompt_(prompt, article);
          promptChars += llmPrompt.length;
          const responseText = aiGenerateJson_(llmPrompt, { maxOutputTokens: 1200, responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA });
          parsed = feeds_safeParseJsonObject_(responseText);
        } catch (err) {
          errors.push(`[${currentSector}] First-pass scoring failed: ${String(err?.message || err)}`);
        }

        if (!parsed && !scoreFetchText) {
          try {
            article = raw_buildLlmArticle_(row, true);
            const retryPrompt = raw_buildLlmScorePrompt_(prompt, article);
            promptChars += retryPrompt.length;
            const retryResponse = aiGenerateJson_(retryPrompt, { maxOutputTokens: 1200, responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA });
            parsed = feeds_safeParseJsonObject_(retryResponse);
          } catch (err) {
            errors.push(`[${currentSector}] Retry scoring failed: ${String(err?.message || err)}`);
          }
        }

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
        nextIndex = i + 1;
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
          recommended_total: scored.filter((item) => raw_isLlmRecommended_(item?.llm || {})).length,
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
      .filter((item) => raw_isLlmRecommended_(item?.llm || {}))
      .sort((a, b) => (Number(b?.llm?.final_score || 0) - Number(a?.llm?.final_score || 0)));

    // Apply diversity caps so no single theme/POI/source dominates the list
    const diversified = raw_applyDiversityCaps_(recommendedCandidates);

    const results = diversified.map((item) => ({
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
      recommended_after_diversity: diversified.length,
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
      maxOutputTokens: 1200,
      responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
    });
    let parsed = feeds_safeParseJsonObject_(responseText);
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
        maxOutputTokens: 1200,
        responseSchema: RAW_LLM_CARD_RESPONSE_SCHEMA
      });
      const parsedRetry = feeds_safeParseJsonObject_(responseText);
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
        llmRecommended: raw_isLlmRecommended_(llm),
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

function raw_writeScoredLlmToRawSheet_(scoredItems) {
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
    const linkNorm = feeds_normalizeLink_(link);
    if (linkNorm && !rowByLink.has(linkNorm)) rowByLink.set(linkNorm, { rowNo, row });
  });

  const updates = [];
  items.forEach((item) => {
    const llm = item?.llm || {};
    const linkNorm = feeds_normalizeLink_(item?.url || item?.link);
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

function raw_writeLlmRankProgressSheet_(payload) {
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
 * Unified article builder for LLM prompts. Used by both weekly picks and raw article scoring.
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

// Backward-compatible aliases
function weekly_buildLlmArticle_(row, fetchText) { return buildLlmArticle_(row, fetchText); }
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
    guide || RAW_LLM_GUIDE_TEXT,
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

// Backward-compatible aliases
function raw_buildLlmPrompt_(userPrompt, article)      { return buildLlmPrompt_(userPrompt, article); }
function raw_buildLlmScorePrompt_(userPrompt, article)  { return buildLlmPrompt_(userPrompt, article); }
function weekly_buildLlmPrompt_(userPrompt, article)    { return buildLlmPrompt_(userPrompt, article, WEEKLY_PICKS_LLM_GUIDE_TEXT); }

function clampText_(text, maxChars) {
  const limit = Number(maxChars);
  const raw = String(text || "");
  if (!Number.isFinite(limit) || limit <= 0 || raw.length <= limit) return raw;
  return raw.slice(0, limit).trim() + "…";
}
