# HorizonScanner — Codebase Guide

Google Apps Script (V8) system for RSS-based horizon-scanning of workforce/workplace policy news.
Built for Ministry of Manpower (MOM) Singapore. Runs as a GAS web app + spreadsheet add-on.

## Quick Reference

- **Runtime**: Google Apps Script V8 (not Node.js — no `require`, no `import`, no npm)
- **All .gs files share one global scope** — functions/constants are visible across files without import
- **Private functions**: suffix with `_` (e.g., `normalizeLink_`) — GAS convention, not enforceable
- **No testing framework** — no test runner, no unit tests. Validate logic manually or via `Logger.log()`
- **Deploy**: Copy .gs/.html files to GAS editor (script.google.com) or use `clasp push`
- **6-min execution limit**: GAS hard cap. Long operations use time budgets (`t0 + maxRuntimeMs`)

## Architecture

```
Config.gs ─── shared constants, helpers (normalizeLink_, headerMap_, isLlmRecommended_, safeDateMs_)
     │
     ├── IngestService.gs ─── RSS feed ingestion pipeline (fetch→parse XML→filter by theme rules→dedup→enrich→LLM filter→write)
     │     └── depends on: StorageRepo_Sheets.gs, AIService.gs, articlefetch.gs
     │
     ├── FeedDiscovery.gs ─── Auto-discover RSS feeds from homepage URLs (HTML parsing + AI suggestion)
     │     └── depends on: AIService.gs
     │
     ├── StorageRepo_Sheets.gs ─── Sheet I/O abstraction (read/write Raw Articles, RSS Feeds, ThemeRules)
     │
     ├── AIService.gs ─── Provider-agnostic AI caller (Gemini/OpenAI) + scoring config generator
     │
     ├── RawLlmSearch.gs ─── LLM-based article scoring & ranking (prompts, batch scoring, progress tracking)
     │     └── depends on: AIService.gs, articlefetch.gs
     │
     ├── articlefetch.gs ─── Lightweight article meta extractor (OG tags, text, images from HTML)
     │
     ├── ExecutiveSummary.gs ─── AI-powered executive summary (select 3-5 top articles via Gemini)
     │     └── depends on: AIService.gs, articlefetch.gs
     │
     ├── ReportLib.gs ─── Report generation helpers (topic blocks, Google News URL resolver, AI summaries)
     │
     ├── Email.gs ─── Email HTML builder (v1: simple, v2: template+CID, v3: +PDF attachments)
     │     └── depends on: EmailTemplateBody.html
     │
     ├── pdf.gs ─── Offline PDF generation (replica/reader modes, image inlining, paywall detection)
     │
     ├── report.gs ─── UI entry points for report generation + approved picks resolution
     │     └── depends on: ReportLib.gs, Email.gs, pdf.gs
     │
     └── UI.gs ─── Web app backend (doGet, RSS/ThemeRules/RawArticles/AI-settings APIs)
           └── HTML templates: index.html, RawArticles.html, RSSFeeds.html, ThemeRules.html
```

## Sheet Column Layouts (Google Sheets as database)

### Raw Articles (header row 1, data from row 2)
| Col | Header | Type |
|-----|--------|------|
| A | Title | string |
| B | Link | URL |
| C | Date | date |
| D | Source | string |
| E | Theme | string |
| F | Point of Interest | string |
| G | Matching Keywords | string |
| H+ | LLM Score, LLM Recommendation, LLM Summary, LLM Reasons | (added dynamically by `raw_ensureLlmColumns_`) |

### RSS Feeds (header row 1, data from row 2)
| Col | Header | Type |
|-----|--------|------|
| A | Source | string |
| B | Feed URL | URL |
| C | Tags | string |
| D | Notes | string |
| E | Active | boolean/checkbox |

### ThemeRules (data starts at row 5, `THEME_RULES_START_ROW`)
| Col | Header | Type |
|-----|--------|------|
| A | Theme | string |
| B | POI (Point of Interest) | string |
| C | Keywords | comma-separated |
| D | Active | boolean |
| E | Exclude Keywords | comma/semicolon/newline-separated |

### Other Sheets
| Sheet | Purpose |
|-------|---------|
| `Weekly Picks` | Curated articles for weekly report (same cols as Raw Articles + Score) |
| `Executive Summary` | AI-selected top 3-5 articles (written by `generateExecutiveSummary()`) |
| `ScoringConfig` | JSON scoring weights/rules |
| `PromptConfig` | A2=persona, B2=weekly_instructions |
| `Raw LLM Rank Cache` | Cached LLM scoring results |
| `Raw LLM Rank Progress` | Batch scoring progress state |
| `Feed Discovery` | A:URL B:SourceName C:Notes D:Status E:FoundFeeds |

## Function Index by File

### Config.gs (84 lines) — Shared constants & helpers
```
const CONTROL_SHEET = "ThemeRules"
const FEEDS_SHEET   = "RSS Feeds"
const RAW_SHEET     = "Raw Articles"
const PICKS_SHEET   = "Weekly Picks"
const INGEST_ALL_ARTICLES = false
const INGEST_PRUNE_DAYS = 14

normalizeLink_(url) → string                   // canonical URL: https, no trailing /, no hash, strips UTM params
headerMap_(headerRow) → {key: 1-based-col}     // lowercase header → column index
isLlmRecommended_(llm) → bool                  // checks publish_recommendation/recommendation for publish/maybe/yes
safeDateMs_(v) → number                        // safe Date→ms parser (0 if invalid)
safeParseJsonObject_(text) → object|null        // lenient JSON parse, handles markdown fences
```

### AIService.gs (543 lines) — Provider-agnostic AI caller
```
const AI_PROVIDER_DEFAULT = "gemini"
const AI_DEFAULT_MAX_OUTPUT_TOKENS = 600
const GEMINI_DEFAULT_MODEL = "gemini-2.0-flash"
const OPENAI_DEFAULT_MODEL = "gpt-4o-mini"
const SCORING_GROUP_KEYS = ["policy","programme","leadership","labourMarket","skills",
  "industrialRelations","evidence","institutions","emergingTrends","foresight","aiContext","keywordDensity"]

aiGenerateText_(prompt, opts) → string          // provider-aware text generation (opts: model, temperature, maxOutputTokens, responseMimeType, responseSchema)
aiGenerateJson_(prompt, opts) → string          // provider-aware JSON generation (returns unparsed JSON string)
aiGenerateJsonBatch_(prompts, opts) → [{ok, text, error}]  // parallel JSON generation via UrlFetchApp.fetchAll()
geminiGenerateText_(prompt, opts) → string      // direct Gemini call
openaiGenerateText_(prompt, opts) → string      // direct OpenAI call (uses /v1/responses endpoint)
geminiGenerateJson_(prompt, modelOpt) → string  // legacy Gemini JSON helper

getAiProvider_() → "gemini"|"openai"            // reads AI_PROVIDER script property
getAiModel_(provider, overrideModel) → string   // resolves model from props/defaults
getAiMaxOutputTokens_(requested) → number       // resolves token limit with cap

ai_generateScoringConfig_(userPrompt, existingCfg, taxonomy) → object  // AI-generated scoring config
sanitizeScoringConfigFull_(cfg, fallback) → object  // strict sanitizer for scoring config
getTaxonomyFromThemeRules_() → {themes[], pois[]}   // reads active themes/POIs

// UI endpoints
ui_generateScoringConfigFromAI_v1(userPrompt, baselineJsonText) → {ok, jsonText}

// Utilities
clampInt_(n, lo, hi), clampNum_(n, lo, hi)
deepMerge_(base, patch) → object
extractFirstJsonObject_(text) → object|null
isValidRegex_(pattern) → bool
```

### StorageRepo_Sheets.gs (237 lines) — Sheet I/O abstraction
```
repo_getSheetOrThrow_(name) → Sheet            // throws if sheet missing
repo_getOrCreateSheet_(name) → Sheet           // creates sheet if missing

// Raw Articles
repo_resetRawArticles_()                        // clear + re-add header
repo_appendRawArticles_(rows) → count           // rows = [[title,link,date,source,theme,poi,keywords],...]
repo_getRawArticleLinks_() → string[]           // all links from col B
repo_pruneRawArticlesByAge_(maxAgeDays) → {removed, kept}

// RSS Feeds
repo_getActiveFeeds_() → [{url, active, sourceName, tags, notes}]
repo_getFeedsColumnMap_(sh) → {source, url, tags, notes, active}  // header-aware column mapping

// Theme Rules
repo_getActiveThemeRules_() → [{theme, poi, keywords[], keywordRegexes[], excludeKeywords[], excludeRegexes[]}]
```

### IngestService.gs (1371 lines) — RSS ingest pipeline
```
var ING_CFG = { ... }    // ingest config object with getters delegating to Config.gs constants
  // Key tuning params: INGEST_FETCH_TIMEOUT_MS=15000, INGEST_MAX_RUNTIME_MS=210000,
  // INGEST_FETCH_BATCH_SIZE=15, INGEST_DAILY_DAYS_BACK=7, INGEST_PRUNE_DAYS=7,
  // INGEST_ENRICH_BORDERLINE=true, INGEST_LLM_PREFILTER=true

// Core pipeline
ingest_importRSS_(daysBack, opts) → {ok, message, errors[], ...}   // main ingest: fetch feeds→parse→filter→dedup→enrich→LLM filter→write
ingest_dailyRawArticles_() → {ok, message, ...}                     // daily trigger handler

// Enrichment & filtering
ingest_enrichBorderlineArticles_(candidates, themeRules, seenTitleKeys, t0, maxRuntimeMs)
ingest_llmPrefilterArticles_(rows, t0, maxRuntimeMs)
ingest_detectFromRules_(textLower, rules) → [{theme, poi, keywords}]
ingest_buildKeywordRegex_(kw) → RegExp|null     // builds word-boundary regex from keyword

// XML parsing
ingest_getFeedEntries_(root) → Element[]         // finds <item> or <entry> elements
ingest_getEntryLink_(entry) → string            // extracts link from RSS/Atom entry
ingest_getChildTextAny_(element, names) → string
ingest_detectSourceFromEntry_(entry) → string

// Helpers
ingest_normalizeLink_(link) → normalizeLink_    // alias
ingest_buildExistingLinkSet_() → Set            // all existing links for dedup
ingest_buildTitleDedupKey_(title) → string      // lowercase dedup key
ingest_shouldSkipAiNoise_(feedUrl, title, desc) → bool
ingest_fixGoogleNewsRssUrl_(url) → string

// Trigger management
ingest_setupDailyRawIngestTrigger_() → {handler, atHour}
ingest_ensureDailyRawIngestTrigger_()
ingest_scheduleDailyLlmScoring_()               // schedules post-ingest LLM scoring

// UI endpoints (called from HTML)
ui_importRSS_daily_v1(), ui_importRSS_7days_v2(), ui_importRSS_14days_v1()
ui_importRSS_30days_v2(), ui_importRSS_all_v2(), ui_importRSS_ping()
ui_freshSearchRawArticles_14days_v1()
ui_resetRawArticlesForFreshSearch_v1()
ui_runDailyLlmScoringForNewArticles_v1(payload)
ui_rereadRescoreAllRawArticles_v1(payload)
ui_pruneRawArticlesNow_v1(payload)
```

### RawLlmSearch.gs (1213 lines) — LLM scoring & ranking
```
// Prompt constants
const LLM_GUIDE_CORE = "..."                    // core scoring prompt (editorial criteria, gates, scoring dimensions)
const LLM_FULL_WRITING_RULES = "..."            // summary/relevance writing rules
const LLM_FULL_SCHEMA = "..."                   // full JSON response schema
const LLM_SCORE_ONLY_SCHEMA = "..."             // minimal JSON schema (gate_pass, score, recommendation)
const WEEKLY_PICKS_LLM_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_FULL_WRITING_RULES + LLM_FULL_SCHEMA
const RAW_LLM_GUIDE_TEXT = WEEKLY_PICKS_LLM_GUIDE_TEXT  // identical
const RAW_LLM_SCORE_ONLY_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_SCORE_ONLY_SCHEMA

const RAW_LLM_MAX_TEXT_CHARS = 6000
const RAW_LLM_SCORE_MAX_TEXT_CHARS = 1200
const RAW_LLM_RANK_TIME_BUDGET_MS = 250000
const RAW_LLM_PARALLEL_BATCH_SIZE = 5          // number of concurrent LLM scoring requests via fetchAll

// LLM response schema for Gemini structured output
const RAW_LLM_CARD_RESPONSE_SCHEMA = { type: "object", properties: { final_score, publish_recommendation, recommendation, article_type, summary, score_reasons[] }, required: [...] }

// Scoring logic
raw_normalizePublishRecommendation_(value) → "publish"|"maybe"|"skip"|""
raw_normalizeScoredLlmPayload_(parsed, fallback) → normalized object
raw_isLlmRecommended_(llm) → isLlmRecommended_  // alias

// Article building for LLM
buildLlmArticle_(row, fetchText) → {title, url, date, source, theme, poi, keywords, text}
buildLlmPrompt_(userPrompt, article, guide?) → string

// Sheet operations
raw_writeScoredLlmToRawSheet_(scoredItems)      // writes LLM results back to Raw Articles sheet
raw_ensureLlmColumns_(sheet, headerValues) → {scoreCol, recCol, summaryCol, reasonsCol}
raw_findHeaderIndex_(headerValues, names) → 0-based index or -1

// Cache/progress (uses dedicated sheets)
raw_saveLlmRankCache_(payload), raw_readLlmRankSheet_(), raw_clearLlmRankSheets_()
raw_setLlmRankProgress_(payload), raw_readLlmRankProgressSheet_(), raw_clearLlmRankProgress_()

// UI endpoints
ui_runWeeklyPicksLlmRank_v1(payload)
ui_runRawArticlesLlmRank_v2(payload)            // batch LLM scoring with progress (payload: {prompt, maxRows, fetchText, sectorBy})
ui_runRawArticleLlmThoughts_v1(payload)         // single-article LLM scoring (payload: {id, prompt, fetchText})
ui_getRawArticlesLlmRankCache_v1()
ui_clearRawArticlesLlmRankCache_v1()
```

### articlefetch.gs (101 lines) — Article meta extractor
```
fetchArticleMeta_(url) → {url, title, description, ogImage, text}
extractImageCandidates_(html) → string[]        // og:image, twitter:image, etc.
extractReadableText_(html) → string             // strips scripts/styles/nav, max 12000 chars
resolveUrl_(value, baseUrl) → string
match_(s, re) → string                          // first capture group
var matchMeta_ = match_                         // alias
cleanText_(s) → string                          // collapse whitespace
```

### ExecutiveSummary.gs (221 lines) — AI executive summary
```
const ES_PROMPT_SHEET = "PromptConfig"
const ES_RAW_SHEET = "Weekly Picks"
const ES_EXEC_SHEET = "Executive Summary"
const ES_MAX_CANDIDATES = 20

generateExecutiveSummary()                      // main entry: reads Weekly Picks → AI selects 3-5 → writes Executive Summary
getPromptConfig_() → {persona, weekly_instructions}
buildExecutivePrompt_(persona, weeklyInstructions, articlesForModel) → string
fetchArticleText(url) → string                  // delegates to fetchArticleMeta_, returns first 3000 chars of text
```

### FeedDiscovery.gs (456 lines) — AI-assisted feed discovery
```
const FEED_DISCOVERY_SHEET = "Feed Discovery"
const MAX_HTML_CHARS_SENT_TO_AI = 12000

DISCOVER_RSS_BUTTON()                           // button entry point
setupFeedDiscoverySheet()                       // creates/repairs Feed Discovery sheet
discoverRssFeedsFromHomepages()                 // main: reads homepage URLs → finds feeds → appends to RSS Feeds

extractFeedCandidatesFromHtml_(baseUrl, html) → string[]   // finds <link type="application/rss+xml"> etc.
verifyFeedUrl_(url) → bool                      // fetches URL, checks if valid RSS/Atom XML
geminiSuggestFeeds_(homepage, html, extractedCandidates) → string[]  // AI suggests feed URLs
looksLikeFeedUrl_(url) → bool                   // heuristic check
buildGoogleNewsSiteRss_(homepage) → string      // builds Google News RSS URL for a domain
normalizeUrlKey_(url) → normalizeLink_          // alias
```

### ReportLib.gs (846 lines) — Report generation helpers
```
rpt_buildTopicsFromLinks_(linksText, opts) → [{topicNo, title, relevance20, summaryHtml, imageUrl, pdfUrl, articleUrl, sectionTitle}]
rpt_parseLinks_(linksText) → string[]           // parses newline/comma-separated URLs
rpt_getMaxReportLinks_() → number               // default 12
rpt_fetchArticleMetaSafe_(finalUrl, inputUrl) → article meta object

// Google News resolution
resolveUrlIfGoogleNews_(url) → string|null      // resolves Google News wrapper to publisher URL
isGoogleNewsWrapper_(u) → bool
tryResolveGoogleNewsViaBatchexecute_(googleNewsUrl) → string|null
resolveByRedirectHops_(startUrl, maxHops) → string

// AI
generateAiBits_(article, themeLabel) → {relevance20, summaryHtml}
generateAiTopicHeader_(article) → string        // AI-generated section title
classifyTopicHeuristic_(article, options) → string

// Rendering
renderTopicBlock_(topicNo, title, relevance20, summaryHtml, imgUrl, pdfUrl, articleUrl) → HTML string
```

### Email.gs (1063 lines) — Email builder (3 versions)
```
// v1: simple HTML email
buildFuturescansEmailHtml_v1_(topics, weekLabel) → HTML string

// v2: Word/Outlook-compatible template with CID inline images
buildEmailFromWordTemplate_v2_(topics, weekLabel, options) → {html, inlineImages[]}

// v3: v2 + PDF attachments
buildFuturescansEmailPackage_v3_(subject, topics, weekLabel, options) → {html, inlineImages[], attachments[]}

// EML generation
buildEmlMultipartRelated_v2_(subject, htmlBody, inlineImages) → EML string
buildEmlMultipartMixed_v3_(subject, htmlBody, inlineImages, attachments) → EML string
saveOutlookDraftEml_v3_(subject, topics, weekLabel, options) → {ok, fileId, fileName, downloadUrl}

// Preview
buildFuturescansPreviewHtml_(topics, weekLabel, options) → HTML string

// Banner handling
getFsBannerFileId_() → string                   // reads FS_BANNER_FILE_ID script property
getFsBannerBlob_() → Blob|null                  // fetches banner image from Drive
getBannerDataUri_() → string                    // banner as data:image URI

// Helpers
enforceFsTypography_(html) → HTML               // Aptos font, smart formatting
cleanWordHtmlCruft_(html) → HTML                // strip Word XML artifacts
email_sourceNameFromUrl_(url) → string          // domain → readable source name
email_titleWithPublication_(title, pubName) → string
escapeHtml_(s), sanitizeHtmlBasic_(html), safeFilename_(name)
toBase64Utf8_(str), toQuotedPrintable_(str), wrapBase64_(b64)
```

### pdf.gs (852 lines) — PDF generation
```
pdf_makeArticlePdf_(url, opts) → {pdfBlob, pdfName, meta, mode}
  // opts: mode("replica"|"reader"), inlineImages(bool), fetchCss(bool), maxImageBytes, maxCssChars

// HTML rendering
pdf_renderReplicaHtml_(rawHtml, baseUrl, meta, opts) → HTML   // full-page replica
pdf_renderReaderHtml_(rawHtml, baseUrl, meta, opts) → HTML    // clean reader view

// Inlining
pdf_inlineImages_(html, baseUrl, opts) → HTML   // converts <img src> to data: URIs
pdf_fetchAndInlineCss_(headInner, baseUrl, opts) → CSS string
pdf_inlineCssBackgroundImages_(cssText, cssBaseUrl, opts) → CSS string

// Extraction
pdf_fetchHtml_(url) → {html, finalUrl}
pdf_extractMeta_(html, baseUrl) → {title, siteName, ogImage, canonicalUrl, ampUrl}
pdf_extractArticleHtml_(html) → string          // finds <article> or main content
pdf_stripHeavyTags_(html) → HTML                // removes script/style/iframe

pdf_htmlToPdfBlob_(html, pdfName) → Blob        // uses Google Docs API to convert HTML→PDF

// UI endpoint
ui_makeArticlePdfFromUrl_v2(url) → {ok, fileId, pdfName, downloadUrl}
```

### report.gs (272 lines) — Report UI entry points
```
// UI endpoints (called from RawArticles.html)
ui_generateFuturescanReportFromLinks(linksText) → {ok, html}
ui_buildOutlookEmlFromLinks_v1(linksText) → {ok, fileId, fileName, downloadUrl}
ui_buildOutlookEmlFromLinks_v2(linksText) → {ok, fileId, fileName, downloadUrl, attachmentCount}
ui_getArticleFullText(url) → {ok, text}
ui_getFuturescansPreviewSample() → {ok, html}
ui_getApprovedPicks() → {ok, links[]}

// Picks resolution
rpt_getApprovedPicks_() → string[]              // reads from Weekly Picks sheet
rpt_getApprovedPicksFromLlm_() → string[]       // reads LLM-recommended articles from Raw Articles
rpt_getWeeklyPicks_() → string[]                // reads from Weekly Picks sheet

// Aliases
rpt_headerMap_(h) → headerMap_(h)
rpt_safeDateMs_(v) → safeDateMs_(v)
rpt_isLlmRecommended_(l) → isLlmRecommended_(l)

ui_debugBanner_v2() → {ok, ...}                 // debug banner image
rpt_getWeekOfMondayLabel_(dateValue) → string   // "Week of Mon DD, YYYY"
```

### UI.gs (1552 lines) — Web app backend
```
const SPREADSHEET_ID = "1TZ6QknTE3LLQtn34UrzOYRHOakZG_QlhyGtruooNGW4"
const THEME_RULES_START_ROW = 5

// Core
doGet() → HtmlOutput                            // web app entry point
include(filename) → HTML string                 // <?!= include('RawArticles') ?> partial inclusion
getSpreadsheet_() → Spreadsheet                 // openById fallback for web app context
onOpen()                                        // installs menu + daily trigger

// Theme Rules API
ui_getThemeRules() → [{row, theme, poi, keywords, active, excludeKeywords}]
ui_saveThemeRules(payload) → {ok}               // payload.edits = [{row, theme, poi, keywords, active, excludeKeywords}]
ui_addThemeRule() → {ok, row}
ui_getThemeRuleDropdowns() → {themes[], pois[]}
ui_getThemeDistribution() → [{theme, count, pct}]

// RSS Feeds API (v2 — paginated)
ui_getRssFeeds(params) → {rows[], total, page, pageSize}
ui_saveRssFeeds(payload) → {ok}                 // payload.edits = [{row, source, url, tags, notes, active}]
ui_addRssFeed() → {ok, row}
ui_createRssFeedFromUrl(payload) → {ok, feeds[], ...}  // AI-discover RSS from homepage URL
ui_deleteRssFeed(payload), ui_deleteRssFeeds(payload)
ui_testRssFeed(payload) → {ok, status, itemCount, latestDate, ...}
ui_buildMomKeywordFeeds(payload) → {ok, feeds[]}
ui_addBulkFeeds(payload) → {ok, added}

// Older feeds API (v1)
ui_getFeeds_v1() → [{source, url, tags, notes, active, row}]
ui_addFeed_v1(feedUrl, sourceName, active, notes) → {ok, row}
ui_setFeedActive_v1(row, isActive)
ui_deleteFeed_v1(row)

// Raw Articles API
ui_getRawArticles_v4(opts) → {rows[], facets}
ui_getRawArticles_bootstrap_v1() → {rows[], facets, ...}  // full bootstrap with all metadata
ui_addCustomArticle_v1(opts) → {ok, row}        // opts: {url, theme?, poi?, keywords?}

// AI Settings
ui_getAiSettings_v1() → {provider, model}
ui_setAiSettings_v1(provider, model)
ui_getPromptDebug_v1() → {prompts}
ui_geminiSuggestFeeds_v1(homepageOrPrompt) → {feeds[]}

// Menu/Trigger handlers
ui_addHorizonScannerMenu_()
ui_installDailyRawIngestTrigger_()
ui_checkDailyRawIngestTrigger_()
ui_runDailyRawIngestNow_()
ui_maybePruneRawArticlesByRetention_()
```

## HTML Frontend → Backend API Map

### RawArticles.html (2651 lines)
Calls: `ui_getRawArticles_bootstrap_v1`, `ui_addCustomArticle_v1`, `ui_importRSS_daily_v1`, `ui_importRSS_7days_v2`, `ui_importRSS_14days_v1`, `ui_importRSS_30days_v2`, `ui_importRSS_all_v2`, `ui_resetRawArticlesForFreshSearch_v1`, `ui_pruneRawArticlesNow_v1`, `ui_runRawArticlesLlmRank_v2`, `ui_runRawArticleLlmThoughts_v1`, `ui_rereadRescoreAllRawArticles_v1`, `ui_generateFuturescanReportFromLinks`, `ui_buildOutlookEmlFromLinks_v2`

### RSSFeeds.html (688 lines)
Calls: `ui_getRssFeeds`, `ui_createRssFeedFromUrl`, `ui_addRssFeed`, `ui_testRssFeed`, `ui_saveRssFeeds`, `ui_deleteRssFeed`, `ui_deleteRssFeeds`, `ui_buildMomKeywordFeeds`, `ui_addBulkFeeds`, `ui_addOneMomFeed`

### ThemeRules.html (930 lines)
Calls: `ui_getThemeRules`, `ui_getThemeRuleDropdowns`, `ui_getThemeDistribution`, `ui_saveThemeRules`, `ui_addThemeRule`

### index.html (456 lines)
Calls: `ui_getAiSettings_v1`, `ui_setAiSettings_v1`, `ui_getPromptDebug_v1`
Includes RawArticles.html, ThemeRules.html, RSSFeeds.html via `<?!= include() ?>`

### EmailTemplateBody.html (130 lines)
Server-side template. Variables: `bannerSrc`, `weekOf`, `topics[]` (each: `sectionTitle`, `barColor`, `title`, `relevance20`, `summaryHtml`, `articleUrl`, `imgSrc`, `attachmentLabel`)

## Coding Conventions

### Naming
- **UI endpoints**: `ui_functionName_v1(payload)` — versioned, called from HTML via `google.script.run`
- **Private helpers**: `functionName_` (trailing underscore)
- **File-prefixed aliases**: `ingest_`, `raw_`, `rpt_`, `feeds_`, `rss_`, `pdf_`, `email_` — delegate to shared helpers in Config.gs
- **Constants**: `UPPER_SNAKE_CASE`

### Patterns
- **UI endpoint returns**: Always return plain objects `{ok: true, ...}` — GAS serializes to client
- **Error handling**: `try/catch` with `Logger.log()` — no throw to client; return `{ok: false, message}`
- **Sheet access**: Use `getSpreadsheet_()` (handles web app context via `openById`), never `SpreadsheetApp.getActiveSpreadsheet()` in UI endpoints
- **Header mapping**: Use `headerMap_(headerRow)` to get `{columnName: 1-basedIndex}` — never hardcode column indices (except for well-known layouts like Raw Articles)
- **Time budgets**: Long operations check `Date.now() - t0 > maxRuntimeMs` to stay under GAS 6-min limit
- **Batch operations**: Process in batches of 10-15 with `UrlFetchApp.fetchAll()` for parallel HTTP
- **URL normalization**: Always use `normalizeLink_(url)` before comparing/deduping URLs
- **JSON from AI**: Always use `safeParseJsonObject_()` — AI may wrap JSON in markdown fences

### GAS-Specific Gotchas
- `const` at top level creates a script-scoped binding (not truly const across files, but GAS treats it as file-global)
- `var` at top level is needed for objects with getters (like `ING_CFG`) due to GAS V8 hoisting
- `UrlFetchApp.fetch()` — use `muteHttpExceptions: true` to avoid throwing on 4xx/5xx
- `SpreadsheetApp.getActiveSpreadsheet()` fails in web app context → use `SpreadsheetApp.openById(SPREADSHEET_ID)`
- `google.script.run` from HTML cannot pass functions, Date objects, or complex prototyped objects — only plain objects/arrays/primitives
- `HtmlService.createTemplateFromFile()` + `.evaluate()` is required for `<?= ?>` / `<?!= ?>` scriptlets to work
- Sheet `getValues()` returns a 2D array; `getRange()` is 1-indexed
- No `fetch()`, no `XMLHttpRequest` in GAS — only `UrlFetchApp`
- No `console.log()` in production — use `Logger.log()` (visible in Apps Script execution log)
- `PropertiesService.getScriptProperties()` is the key-value store for API keys and config

### AI Provider Integration
- **Gemini**: `https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent`
  - Auth via `x-goog-api-key` header
  - Supports `responseSchema` for structured JSON output
- **OpenAI**: `https://api.openai.com/v1/responses`
  - Auth via `Authorization: Bearer` header
  - Supports `json_schema` response format

## Script Properties (key-value config)

| Property | Purpose | Default |
|----------|---------|---------|
| `AI_PROVIDER` | "gemini" or "openai" | "gemini" |
| `AI_MODEL` | model override | gemini-2.0-flash / gpt-4o-mini |
| `AI_MAX_OUTPUT_TOKENS` | token cap | 600 |
| `GEMINI_API_KEY` | Gemini API key | (required) |
| `OPENAI_API_KEY` | OpenAI API key | (if using openai) |
| `FS_BANNER_FILE_ID` | Drive file ID for email banner image | — |
| `RAW_INGEST_LAST_RUN` | timestamp of last ingest | — |
| `RAW_INGEST_LAST_STATUS` | ok/error | — |

## File-Specific Aliases (backward compatibility)

```
ingest_normalizeLink_ → normalizeLink_     (Config.gs)
feeds_normalizeLink_  → normalizeLink_     (Config.gs)
normalizeUrlKey_      → normalizeLink_     (Config.gs)
rpt_headerMap_        → headerMap_         (Config.gs)
rpt_safeDateMs_       → safeDateMs_        (Config.gs)
rpt_isLlmRecommended_ → isLlmRecommended_ (Config.gs)
raw_isLlmRecommended_ → isLlmRecommended_ (Config.gs)
matchMeta_            → match_             (articlefetch.gs)
```

## Legacy / Archive

- `Picks_UI_and_Scoring` (no .gs extension) — archived scoring module, not loaded by GAS
  - Only `sc_getConfigSafe_()` is referenced from AIService.gs as fallback
