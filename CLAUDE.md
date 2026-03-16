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
- **Timezone**: Asia/Singapore (configured in appscript.json)
- **OAuth scopes**: `script.external_request`, `drive.readonly`, `spreadsheets`

## Directory Structure

```
HorizonScanner/
├── src/                              # All GAS source (clasp rootDir)
│   ├── core/                         # Shared constants, config, storage
│   │   ├── Config.gs                 # Constants, helpers (normalizeLink_, headerMap_, safeDateMs_)
│   │   └── StorageRepo_Sheets.gs     # Sheet I/O abstraction (Raw Articles, RSS Feeds, ThemeRules, Article Repository)
│   ├── services/                     # Data ingestion & AI processing
│   │   ├── AIService.gs              # Provider-agnostic AI caller (Gemini/OpenAI) + scoring config
│   │   ├── IngestService.gs          # RSS feed ingestion pipeline (fetch→parse→filter→dedup→enrich→write)
│   │   ├── FeedDiscovery.gs          # Auto-discover RSS feeds from homepage URLs (HTML parsing + AI)
│   │   ├── RawLlmSearch.gs           # LLM-based article scoring & ranking (prompts, batch, progress)
│   │   └── articlefetch.gs           # Lightweight article meta extractor (OG tags, text, images)
│   ├── report/                       # Report generation & delivery
│   │   ├── ReportLib.gs              # Report helpers (topic blocks, Google News resolver, AI summaries)
│   │   ├── Email.gs                  # Email HTML builder (v1: simple, v2: template+CID, v3: +PDF)
│   │   ├── pdf.gs                    # PDF generation (replica/reader modes, image inlining)
│   │   └── report.gs                 # UI entry points for report generation + picks resolution
│   ├── ui/                           # Web app backend
│   │   └── UI.gs                     # doGet, RSS/ThemeRules/RawArticles/ArticleRepo/AI-settings APIs
│   ├── html/                         # HTML templates (frontend)
│   │   ├── index.html                # Main app shell (includes other templates via <?!= include() ?>)
│   │   ├── RawArticles.html          # Raw Articles tab UI
│   │   ├── RSSFeeds.html             # RSS Feeds tab UI
│   │   ├── ThemeRules.html           # Theme Rules tab UI
│   │   ├── ArticleRepository.html    # Article Repository tab UI
│   │   └── EmailTemplateBody.html    # Server-side email template
│   └── appscript.json                # GAS manifest (scopes, timezone, runtime)
├── docs/                             # Documentation & assets
│   ├── FutureScans_Intelligence_Demo_Slides.pptx
│   └── create_demo_slides.py
├── archive/                          # Legacy/archived code (not loaded by GAS)
│   └── Picks_UI_and_Scoring
├── CLAUDE.md
└── README.md
```

## Architecture (dependency graph)

```
Config.gs ─── shared constants, helpers (normalizeLink_, headerMap_, isLlmRecommended_, safeDateMs_)
     │
     ├── IngestService.gs ─── RSS feed ingestion pipeline
     │     └── depends on: StorageRepo_Sheets.gs, AIService.gs, articlefetch.gs, ReportLib.gs
     │
     ├── FeedDiscovery.gs ─── Auto-discover RSS feeds
     │     └── depends on: AIService.gs
     │
     ├── StorageRepo_Sheets.gs ─── Sheet I/O abstraction
     │
     ├── AIService.gs ─── Provider-agnostic AI caller (Gemini/OpenAI)
     │
     ├── RawLlmSearch.gs ─── LLM-based article scoring & ranking
     │     └── depends on: AIService.gs, articlefetch.gs
     │
     ├── articlefetch.gs ─── Lightweight article meta extractor
     │
     ├── ReportLib.gs ─── Report generation helpers
     │
     ├── Email.gs ─── Email HTML builder (v1/v2/v3)
     │     └── depends on: EmailTemplateBody.html
     │
     ├── pdf.gs ─── PDF generation
     │
     ├── report.gs ─── Report UI entry points
     │     └── depends on: ReportLib.gs, Email.gs, pdf.gs
     │
     └── UI.gs ─── Web app backend
           └── HTML templates: index.html, RawArticles.html, RSSFeeds.html, ThemeRules.html, ArticleRepository.html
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

### Article Repository (header row 1, data from row 2)
| Col | Header | Type |
|-----|--------|------|
| A | Title | string |
| B | Link | URL |
| C | Published Date | date |
| D | Source | string |
| E | Theme | string |
| F | Point of Interest | string |
| G | Section Title | string |
| H | LLM Summary | string |
| I | Relevance | string |
| J | LLM Score | number |
| K | Report Week | string |
| L | Date Sent | date |
| M | Tags | string |
| N | Notes | string |
| O | PDF File ID | string |

### Other Sheets
| Sheet | Purpose |
|-------|---------|
| `Weekly Picks` | Curated articles for weekly report (same cols as Raw Articles + Score) |
| `ScoringConfig` | JSON scoring weights/rules |
| `PromptConfig` | A2=persona, B2=weekly_instructions |
| `Raw LLM Rank Cache` | Cached LLM scoring results |
| `Raw LLM Rank Progress` | Batch scoring progress state |
| `Raw LLM Rank Meta` | Metadata for LLM rank cache |
| `Feed Discovery` | A:URL B:SourceName C:Notes D:Status E:FoundFeeds |
| `Article Repository` | Archived articles from sent reports (see StorageRepo_Sheets.gs) |

## Function Index by File

### src/core/Config.gs — Shared constants & helpers
```
const CONTROL_SHEET = "ThemeRules"
const FEEDS_SHEET   = "RSS Feeds"
const RAW_SHEET     = "Raw Articles"
const PICKS_SHEET   = "Weekly Picks"
const REPO_SHEET    = "Article Repository"
const INGEST_ALL_ARTICLES = false
const INGEST_PRUNE_DAYS = 14

normalizeLink_(url) → string                   // canonical URL: https, no trailing /, no hash, strips UTM params
headerMap_(headerRow) → {key: 1-based-col}     // lowercase header → column index
isLlmRecommended_(llm) → bool                  // checks publish_recommendation/recommendation for publish/maybe/yes
safeDateMs_(v) → number                        // safe Date→ms parser (0 if invalid)
safeParseJsonObject_(text) → object|null        // lenient JSON parse, handles markdown fences
escapeHtml_(s) → string                        // HTML-escape &, <, >, ", '
decodeHtmlEntities_(s) → string                // decode &amp; &lt; &gt; &quot; &#39; &#x27; &#x2F;
buildImageProxyUrl_(url) → string              // weserv.nl image proxy URL
safeFilename_(name, fallback?) → string        // sanitize filename (default fallback "file")
```

### src/services/AIService.gs (702 lines) — Provider-agnostic AI caller
```
const AI_PROVIDER_DEFAULT = "gemini"
const AI_DEFAULT_MAX_OUTPUT_TOKENS = 600
const GEMINI_DEFAULT_MODEL = "gemini-2.0-flash"
const OPENAI_DEFAULT_MODEL = "gpt-4o-mini"
const SCORING_GROUP_KEYS = ["policy","programme","leadership","labourMarket","skills",
  "industrialRelations","evidence","institutions","emergingTrends","foresight","aiContext","keywordDensity"]

// Provider config
getAiProvider_() → "gemini"|"openai"            // reads AI_PROVIDER script property
getAiModel_(provider, overrideModel) → string   // resolves model from props/defaults
getAiMaxOutputTokens_(requested) → number       // resolves token limit with cap
getGeminiApiKey_() → string                     // reads GEMINI_API_KEY script property
getOpenAiApiKey_() → string                     // reads OPENAI_API_KEY script property

// Text generation
aiGenerateText_(prompt, opts) → string          // provider-aware text generation (opts: model, temperature, maxOutputTokens, responseMimeType, responseSchema)
geminiGenerateText_(prompt, opts) → string      // direct Gemini call
openaiGenerateText_(prompt, opts) → string      // direct OpenAI call (uses /v1/responses endpoint)

// JSON generation
aiGenerateJson_(prompt, opts) → string          // provider-aware JSON generation (returns unparsed JSON string)
geminiGenerateJson_(prompt, modelOpt) → string  // legacy Gemini JSON helper

// Batch operations
aiGenerateJsonBatch_(prompts, opts) → [{ok, text, error}]              // parallel JSON generation (delegates by provider)
aiGenerateJsonBatchGemini_(prompts, opts, temp, tokens) → [{ok, text, error}]  // Gemini batch via UrlFetchApp.fetchAll()
aiGenerateJsonBatchOpenAI_(prompts, opts, temp, tokens) → [{ok, text, error}]  // OpenAI batch via UrlFetchApp.fetchAll()

// Scoring config
ai_generateScoringConfig_(userPrompt, existingCfg, taxonomy) → object  // AI-generated scoring config
sanitizeScoringConfigFull_(cfg, fallback) → object  // strict sanitizer for scoring config
normalizeWeights_(w, fallbackWeights, groupKeys) → object   // normalize weight values
normalizeKeywordGroups_(g, fallbackGroups, groupKeys) → object  // normalize keyword groups
getTaxonomyFromThemeRules_() → {themes[], pois[]}   // reads active themes/POIs

// UI endpoints
ui_generateScoringConfigFromAI_v1(userPrompt, baselineJsonText) → {ok, jsonText}

// Utilities
clampInt_(n, lo, hi), clampNum_(n, lo, hi)
deepMerge_(base, patch) → object
extractFirstJsonObject_(text) → object|null
isValidRegex_(pattern) → bool
```

### src/core/StorageRepo_Sheets.gs (505 lines) — Sheet I/O abstraction
```
repo_getSheetOrThrow_(name) → Sheet            // throws if sheet missing
repo_getOrCreateSheet_(name) → Sheet           // creates sheet if missing
repo_getRawSheetName_() → string               // returns RAW_SHEET constant
repo_getFeedsSheetName_() → string             // returns FEEDS_SHEET constant
repo_getControlSheetName_() → string           // returns CONTROL_SHEET constant

// Raw Articles
repo_resetRawArticles_()                        // clear + re-add header
repo_appendRawArticles_(rows) → count           // rows = [[title,link,date,source,theme,poi,keywords],...]
repo_getRawArticleLinks_() → string[]           // all links from col B
repo_pruneRawArticlesByAge_(maxAgeDays) → {removed, kept}
repo_ensureRawArticlesHeader_(sh)               // ensures Raw Articles sheet has proper header row
repo_shrinkRawArticleRange_(firstRow, originalCount, keptRows)  // delete leftover rows after LLM pre-filter

// RSS Feeds
repo_getActiveFeeds_() → [{url, active, sourceName, tags, notes}]
repo_getFeedsColumnMap_(sh) → {source, url, tags, notes, active}  // header-aware column mapping
repo_getFeedsMaxCol_(map) → number             // max column index from feed column map
repo_normalizeFeedHeader_(value) → string      // normalize feed header for flexible mapping

// Article Repository (archived articles from sent reports)
repo_getRepoSheetName_() → string              // returns REPO_SHEET constant
var REPO_HEADER_ = [...]                       // 15-column header: Title, Link, Published Date, Source, Theme, POI, Section Title, LLM Summary, Relevance, LLM Score, Report Week, Date Sent, Tags, Notes, PDF File ID
repo_ensureRepoHeader_(sh)                     // ensures header row exists
repo_appendRepoArticles_(rows) → {count}       // append rows to Article Repository sheet
repo_getRepoArticleLinks_() → Set              // all links from col B as Set for dedup
repo_stripHtml_(html) → string                 // strip HTML tags for plain-text storage
repo_enrichTopicFromRawSheet_(articleUrl) → {theme, poi, publishedDate, llmScore}  // look up article in Raw Articles
repo_getOrCreateThemeFolder_(parentFolder, theme) → Folder  // Drive folder management
repo_savePdfToArchive_(pdfBlob, title, theme, publishedDate) → {fileId, fileUrl}  // save PDF to Drive archive
repo_archiveTopicsToRepo_(topics, weekLabel, attachments) → {archived}  // main archival function after email generation

// Theme Rules
repo_getActiveThemeRules_() → [{theme, poi, keywords[], keywordRegexes[], excludeKeywords[], excludeRegexes[]}]
```

### src/services/IngestService.gs (1529 lines) — RSS ingest pipeline
```
var ING_CFG = { ... }    // ingest config object with getters delegating to Config.gs constants
  // Key tuning params: INGEST_FETCH_TIMEOUT_MS=15000, INGEST_MAX_RUNTIME_MS=210000,
  // INGEST_FETCH_BATCH_SIZE=15, INGEST_DAILY_DAYS_BACK=7, INGEST_PRUNE_DAYS=7,
  // INGEST_MAX_FEED_XML_CHARS=1200000, INGEST_MAX_ENTRIES_PER_FEED=80,
  // INGEST_ENRICH_BORDERLINE=true, INGEST_ENRICH_MAX_ARTICLES=30,
  // INGEST_LLM_PREFILTER=true, INGEST_LLM_PREFILTER_BATCH=15

var INGEST_PROGRESS_CACHE_KEY_ = "INGEST_PROGRESS_V1"

// Core pipeline
ingest_importRSS_(daysBack, opts) → {ok, message, stats, errors, debug}  // main ingest: fetch feeds→parse→filter→dedup→enrich→LLM filter→write
ingest_dailyRawArticles_() → {ok, message, prune, stats, llm, ...}       // daily trigger handler

// Progress tracking (CacheService-based)
ingest_setProgress_(phase, detail)              // write progress to CacheService
ingest_clearProgress_()                         // clear progress cache

// Enrichment & filtering
ingest_enrichBorderlineArticles_(candidates, themeRules, seenTitleKeys, t0, maxRuntimeMs) → {rows, attempted, errors}
ingest_llmPrefilterArticles_(rows, t0, maxRuntimeMs) → {filtered, checked, removed, kept_unfiltered, errors}
ingest_detectFromRules_(textLower, rules) → [{theme, poi, keywords}]
ingest_buildKeywordRegex_(kw) → RegExp|null     // builds word-boundary regex from keyword
ingest_parseKeywords_(s) → string[]             // parse keyword string to array
ingest_shouldIngestAll_() → bool                // checks INGEST_ALL_ARTICLES flag
ingest_stripHtmlForMatching_(html) → string     // strip HTML tags for keyword matching
ingest_escapeRegex_(s) → string                 // escape regex special chars

// XML parsing
ingest_getFeedEntries_(root) → Element[]         // finds <item> or <entry> elements
ingest_getEntryLink_(entry) → string            // extracts link from RSS/Atom entry
ingest_getChildTextAny_(element, names) → string
ingest_getChildByLocalName_(el, localName) → Element|null
ingest_getChildrenByLocalName_(el, localName) → Element[]
ingest_detectSourceFromEntry_(entry) → string
ingest_getLocalName_(el) → string

// Deduplication & URL helpers
ingest_buildExistingLinkSet_() → Set            // all existing links for dedup
ingest_buildExistingDedupSets_() → {links: Set, titles: Set}  // separate title + link dedup sets
ingest_buildTitleDedupKey_(title) → string      // lowercase dedup key
ingest_resolveGoogleNewsLink_(url) → string     // resolve Google News wrapper URL

// Google News helpers
ingest_fixGoogleNewsRssUrl_(url) → string       // normalize Google News RSS URLs
ingest_shouldSkipAiNoise_(feedUrl, title, desc) → bool  // filter AI-noise Google News feeds
ingest_getGoogleNewsQuery_(url) → string        // extract query param from Google News URL
ingest_queryLooksAiFocused_(queryLower) → bool  // heuristic for AI-heavy queries

// Trigger management
ingest_setupDailyRawIngestTrigger_() → {ok, handler, message}
ingest_ensureDailyRawIngestTrigger_()

// Daily LLM scoring
ingest_scheduleDailyLlmScoring_() → {ok, status, handler, ...}  // schedules post-ingest LLM scoring
ingest_runDailyLlmScoringJob_()                 // time-based trigger handler
ingest_runDailyLlmScoringForNewArticles_(opts) → {ok, status, meta, errors}

// UI endpoints (called from HTML)
ui_importRSS_daily_v1(), ui_importRSS_7days_v2(), ui_importRSS_14days_v1()
ui_importRSS_30days_v2(), ui_importRSS_all_v2()
ui_importRSS_ping() → {ok, now, _sig}
ui_getIngestProgress_v1() → {ok, phase, detail, ts}         // frontend polling for ingest progress
ui_freshSearchRawArticles_14days_v1() → {ok, ...}           // reset + ingest + LLM score pipeline
ui_resetRawArticlesForFreshSearch_v1() → {ok, ...}
ui_runDailyLlmScoringForNewArticles_v1(payload)
ui_rereadRescoreAllRawArticles_v1(payload)
ui_pruneRawArticlesNow_v1(payload)
```

### src/services/RawLlmSearch.gs (1221 lines) — LLM scoring & ranking
```
// Prompt constants
const LLM_GUIDE_CORE = "..."                    // core scoring prompt (editorial criteria, gates, scoring dimensions)
const LLM_FULL_WRITING_RULES = "..."            // summary/relevance writing rules
const LLM_FULL_SCHEMA = "..."                   // full JSON response schema
const LLM_SCORE_ONLY_SCHEMA = "..."             // minimal JSON schema (gate_pass, score, recommendation)
const RAW_LLM_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_FULL_WRITING_RULES + LLM_FULL_SCHEMA
const RAW_LLM_SCORE_ONLY_GUIDE_TEXT = LLM_GUIDE_CORE + LLM_SCORE_ONLY_SCHEMA

const RAW_LLM_MAX_TEXT_CHARS = 6000
const RAW_LLM_SCORE_MAX_TEXT_CHARS = 1200
const RAW_LLM_RANK_CACHE_KEY = "RAW_LLM_RANK_CACHE_V1"
const RAW_LLM_RANK_PROGRESS_KEY = "RAW_LLM_RANK_PROGRESS_V1"
const RAW_LLM_RANK_TIME_BUDGET_MS = 250000
const RAW_LLM_PARALLEL_BATCH_SIZE = 5          // number of concurrent LLM scoring requests via fetchAll
const RAW_LLM_RANK_SHEET = "Raw LLM Rank Cache"
const RAW_LLM_RANK_META_SHEET = "Raw LLM Rank Meta"
const RAW_LLM_RANK_PROGRESS_SHEET = "Raw LLM Rank Progress"
const RAW_LLM_SCORE_COL, RAW_LLM_REC_COL, RAW_LLM_SUMMARY_COL, RAW_LLM_REASONS_COL  // column header strings

// LLM response schema for Gemini structured output
const RAW_LLM_CARD_RESPONSE_SCHEMA = { type: "object", properties: { final_score, publish_recommendation, recommendation, article_type, summary, score_reasons[] }, required: [...] }

// Scoring logic
raw_normalizePublishRecommendation_(value) → "publish"|"maybe"|"skip"|""
raw_normalizeScoredLlmPayload_(parsed, fallback) → normalized object
// Sectoring (grouping results by theme/poi/source)
raw_normalizeSectorBy_(value) → "theme"|"poi"|"source"
raw_getRowSectorKey_(row, sectorBy) → string

// Article building for LLM
buildLlmArticle_(row, fetchText) → {title, url, date, source, theme, poi, keywords, text}
buildLlmPrompt_(userPrompt, article, guide?) → string
raw_buildLlmArticle_(row, fetchText) → buildLlmArticle_   // alias
raw_buildLlmPrompt_(userPrompt, article) → buildLlmPrompt_  // alias
raw_buildLlmScorePrompt_(userPrompt, article) → buildLlmPrompt_  // alias
raw_buildFallbackSummary_(article, row) → string   // fallback when LLM fails

// Sheet operations
raw_writeScoredLlmToRawSheet_(scoredItems)      // writes LLM results back to Raw Articles sheet
raw_ensureLlmColumns_(sheet, headerValues) → {scoreCol, recCol, summaryCol, reasonsCol}
raw_findHeaderIndex_(headerValues, names) → 0-based index or -1

// Cache/progress (Properties + dedicated sheets for persistence)
raw_saveLlmRankCache_(payload)                  // save to Properties + Sheet
raw_getOrCreateSheet_(name) → Sheet
raw_clearLlmRankSheets_()                       // delete cache sheets
raw_writeLlmRankSheet_(payload)                 // write cache to sheet
raw_readLlmRankSheet_() → object                // read cache from sheet

raw_getLlmRankProgress_() → object              // read progress from Properties
raw_setLlmRankProgress_(payload)                // update progress
raw_clearLlmRankProgress_()                     // clear progress
raw_clearLlmRankProgressSheet_()                // delete progress sheet
raw_writeLlmRankProgressSheet_(payload)         // write progress to sheet
raw_readLlmRankProgressSheet_() → object        // read progress from sheet

// Utilities
estimateTokensFromChars_(chars) → number        // rough token estimate
clampText_(text, maxChars) → string             // truncate with ellipsis

// UI endpoints
ui_runRawArticlesLlmRank_v2(payload)            // batch LLM scoring with progress (payload: {prompt, maxRows, fetchText, sectorBy})
ui_runRawArticleLlmThoughts_v1(payload)         // single-article LLM scoring (payload: {id, prompt, fetchText})
ui_getRawArticlesLlmRankCache_v1()
ui_clearRawArticlesLlmRankCache_v1()
```

### src/services/articlefetch.gs (107 lines) — Article meta extractor
```
fetchArticleMeta_(url) → {url, title, description, ogImage, text}
extractImageCandidates_(html) → string[]        // og:image, twitter:image, etc.
extractReadableText_(html) → string             // strips scripts/styles/nav, max 12000 chars
resolveUrl_(value, baseUrl) → string
match_(s, re) → string                          // first capture group
cleanText_(s) → string                          // collapse whitespace
```

### src/services/FeedDiscovery.gs (456 lines) — AI-assisted feed discovery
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
detectHeaderRow_(sh) → number                   // find header row in Feed Discovery sheet
fetchHtml_(url) → string                        // fetch HTML from URL
appendFeeds_(feedsSh, feedUrls, existingSet, sourceName, notes)
loadExistingFeedUrls_(feedsSh) → Set
dedupeList_(arr) → string[]
toAbsoluteUrl_(baseUrl, maybeRelative) → string
getAttr_(tag, attrName) → string
deriveSourceName_(homepage) → string
```

### src/report/ReportLib.gs (888 lines) — Report generation helpers
```
rpt_buildTopicsFromLinks_(linksText, opts) → [{topicNo, title, relevance20, summaryHtml, imageUrl, pdfUrl, articleUrl, sectionTitle}]
rpt_parseLinks_(linksText) → string[]           // parses newline/comma-separated URLs
rpt_getMaxReportLinks_() → number               // default 12
rpt_fetchArticleMetaSafe_(finalUrl, inputUrl) → article meta object
rpt_makeArticlePdfFromUrl_(articleUrl) → {pdfBlob, ...}
rpt_buildArticleSourceText_(article) → string   // combine text and description

// Google News resolution (multi-strategy: token decode → batchexecute → scrape → redirect)
resolveUrlIfGoogleNews_(url) → string|null      // resolves Google News wrapper to publisher URL
isGoogleNewsWrapper_(u) → bool
extractGoogleNewsToken_(u) → string             // extract base64 token from Google News URL
decodeGoogleNewsTokenToUrl_(token) → string     // decode token to publisher URL
extractAllHttpUrlsFromBinary_(bin) → string[]   // extract URLs from decoded binary
pickBestPublisherUrl_(urls) → string            // select best URL from candidates
tryResolveGoogleNewsViaBatchexecute_(googleNewsUrl) → string|null
scrapePublisherFromWrapperHtml_(u) → string     // fallback: scrape from wrapper HTML
resolveByRedirectHops_(startUrl, maxHops) → string
isGoodPublisherCandidate_(u) → bool             // validate publisher URL candidate
isGoodResolvedPublisherUrl_(u) → bool           // stricter validation for resolved URL
isNamespaceOrSpecUrl_(u) → bool                 // detect W3C/schema.org namespace URLs
isBadPublisherCandidate_(u) → bool             // detect Google infra/tracking/ad URLs to exclude
absolutizeUrl_(base, maybeRelative) → string

// AI
generateAiBits_(article, themeLabel) → {relevance20, summaryHtml}
isBlockedArticleText_(text) → bool              // detect paywall/access denial
generateAiTopicHeader_(article) → string        // AI-generated section title
getReportTopicOptions_() → string[]             // available topic labels
isReportTopicOption_(value, options) → bool
classifyTopicHeuristic_(article, options) → string
fallbackAi_(article) → {relevance20, summaryHtml}  // fallback when AI fails
fallbackRelevance20_() → string

// Rendering
renderTopicBlock_(topicNo, title, relevance20, summaryHtml, imgUrl, pdfUrl, articleUrl) → HTML string
tryFetchImageBlob_(imgUrl) → Blob|null          // fetch image with proxy fallback

// Text utilities
safeTitle_(title, url) → string
safeTextSnippet_(s, maxLen) → string
cleanForModel_(s) → string                     // clean text for AI input
safeJsonParse_(raw) → object|null              // lenient JSON parser
```

### src/report/Email.gs (1194 lines) — Email builder (3 versions)
```
// v1: simple HTML email
buildFuturescansEmailHtml_v1_(topics, weekLabel) → HTML string
renderEmailTopicBlock_v1_(t) → HTML string      // individual topic block for v1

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
buildPreviewBannerDataUrl_() → string           // banner data URL for preview
buildPreviewImageDataUrl_(label) → string       // placeholder image data URL

// Banner handling
getFsBannerFileId_() → string                   // reads FS_BANNER_FILE_ID script property
getFsBannerBlob_() → Blob|null                  // fetches banner image from Drive
getBannerDataUri_() → string                    // banner as data:image URI
normalizeDriveFileId_(value) → string           // validate/normalize Drive file ID
resolveBannerFile_(file) → Blob                 // resolve banner file to blob

// Publication & title
email_sourceNameFromUrl_(url) → string          // domain → readable source name
email_titleWithPublication_(title, pubName) → string  // append publication to title
email_publicationName_(topic) → string          // extract publication from topic
var KNOWN_PUBLICATION_NAMES_ = { ... }          // domain → publication name mapping

// Image helpers
email_getImageFallbackUrl_(url) → string        // fallback image URL (proxy or empty)
tryFetchImageBlobSafe_(url) → Blob|null         // fetch image with error handling
tryFetchProxyImageBlob_(url) → Blob|null        // fetch via proxy with error handling

// Typography & sanitization
enforceFsTypography_(html) → HTML               // Aptos font, smart formatting
cleanWordHtmlCruft_(html) → HTML                // strip Word XML artifacts
sanitizeHtmlBasic_(html)

// MIME & encoding
toBase64Utf8_(str), toQuotedPrintable_(str), wrapBase64_(b64)
isOutlookInlineImageMime_(mime) → bool
guessExtFromMime_(mime) → string                // file extension from MIME type
buildInlineFilename_(baseName, mime) → string   // inline attachment filename
normalizeInlineFilename_(filename, mime) → string

// Utilities
formatErr_(e) → string                          // format error for logging
```

### src/report/pdf.gs (852 lines) — PDF generation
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
pdf_inlineStyleBackgroundImages_(html, baseUrl, opts) → HTML

// Extraction
pdf_fetchHtml_(url) → {html, finalUrl}
pdf_extractMeta_(html, baseUrl) → {title, siteName, ogImage, canonicalUrl, ampUrl}
pdf_extractArticleHtml_(html) → string          // finds <article> or main content
pdf_stripHeavyTags_(html) → HTML                // removes script/style/iframe
pdf_extractHeadInner_(html) → string
pdf_extractBodyInner_(html) → string
pdf_sanitizeContentHtml_(contentHtml) → HTML

// CSS processing
pdf_expandCssImports_(cssText, cssBaseUrl, opts) → CSS
pdf_rewriteCssUrlsToAbsolute_(cssText, cssBaseUrl) → CSS
pdf_fetchText_(url, maxChars) → string

// PDF conversion
pdf_htmlToPdfBlob_(html, pdfName) → Blob        // uses Google Docs API to convert HTML→PDF

// Utilities
pdf_normalizeUrl_(url) → string
pdf_findMeta_(html, attrRegex) → string
pdf_findLinkHref_(html, attrRegex) → string
pdf_findTag_(html, re) → string
pdf_buildInjectedCss_(opts) → CSS
pdf_replicaHeaderBanner_(meta, baseUrl) → HTML
pdf_captureTagOpen_(html, tagName) → string
pdf_collectImgCandidates_(imgTag) → string[]
pdf_parseSrcset_(srcset) → [{url, w}]
pdf_fetchBinary_(url, maxBytes) → Blob
pdf_getAttr_(tag, attr) → string
pdf_setAttr_(tag, attr, value) → string
pdf_wordCount_(html) → number
pdf_stripTags_(s) → string
pdf_escapeAttr_(s) → string                     // escapeHtml_ + backtick encoding
pdf_defaultEmailOpts_() → object
pdf_maybeSave_(pdfBlob, pdfName, title, siteName)

// UI endpoint
ui_makeArticlePdfFromUrl_v2(url) → {ok, fileId, pdfName, downloadUrl}
```

### src/report/report.gs (333 lines) — Report UI entry points
```
const MAX_REPORT_LINKS = 5                      // max articles in report
const RPT_TOPICS_CACHE_KEY_ = "RPT_TOPICS_CACHE_V1"
const RPT_TOPICS_CACHE_TTL_ = 600               // 10 minutes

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

ui_debugBanner_v2() → {ok, ...}                 // debug banner image
rpt_getWeekOfMondayLabel_(dateValue) → string   // "Week of Mon DD, YYYY"
rpt_startOfWeekMonday_(dateValue, tz) → Date    // Monday start of week

// Topic caching (preview → email reuse)
rpt_topicsCacheFingerprint_(linksText) → string // sorted URL fingerprint for cache key
rpt_cacheTopics_(linksText, topics)             // store topics in CacheService
rpt_getCachedTopics_(linksText) → topics|null   // retrieve cached topics if fingerprint matches
```

### src/ui/UI.gs (1828 lines) — Web app backend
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
ui_getSitemapSuggestionsForExistingFeeds(payload) → {ok, ...}  // discover feeds via sitemap.xml

// RSS feed internal helpers
rss_parseKeywordList_(raw) → string[]           // parse comma/semicolon/newline keywords
rss_extractDomainFromUrl_(url) → string         // extract domain from URL
rss_buildSitemapCandidatesForDomain_(domain) → string[]
rss_buildKeywordSearchFeedsForDomain_(domain, keywords) → string[]
rss_verifySitemapUrl_(url) → bool               // verify sitemap.xml validity
rss_buildGoogleNewsSearchFeed_(query) → string  // build Google News search RSS URL

// Older feeds API (v1)
ui_getFeeds_v1() → [{source, url, tags, notes, active, row}]
ui_addFeed_v1(feedUrl, sourceName, active, notes) → {ok, row}
ui_setFeedActive_v1(row, isActive)
ui_deleteFeed_v1(row)

// Raw Articles API
ui_getRawArticles_v4(opts) → {rows[], facets}
ui_getRawArticles_bootstrap_v1() → {rows[], facets, ...}  // full bootstrap with all metadata
ui_addCustomArticle_v1(opts) → {ok, row}        // opts: {url, theme?, poi?, keywords?}
ui_setArticleCarryOver_v1(payload) → {ok, updated}  // toggle carry-over flag; payload: {rows: [{id, carryOver}]}

// Article Repository API
ui_getRepoArticles_v1() → {rows[], facets, meta}  // bootstrap load for Article Repository tab
ui_updateRepoArticle_v1(payload) → {ok}         // update tags/notes; payload: {rowIndex, tags?, notes?}
ui_deleteRepoArticles_v1(payload) → {ok, removed}  // delete by row indices; payload: {rowIndices[]}
ui_manualArchiveArticle_v1(payload) → {ok, ...}  // manually archive article by URL; payload: {url}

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

### src/html/RawArticles.html (2991 lines)
Calls: `ui_getRawArticles_bootstrap_v1`, `ui_addCustomArticle_v1`, `ui_setArticleCarryOver_v1`, `ui_importRSS_daily_v1`, `ui_importRSS_7days_v2`, `ui_importRSS_14days_v1`, `ui_importRSS_30days_v2`, `ui_importRSS_all_v2`, `ui_getIngestProgress_v1`, `ui_resetRawArticlesForFreshSearch_v1`, `ui_pruneRawArticlesNow_v1`, `ui_runRawArticlesLlmRank_v2`, `ui_runRawArticleLlmThoughts_v1`, `ui_runDailyLlmScoringForNewArticles_v1`, `ui_rereadRescoreAllRawArticles_v1`, `ui_generateFuturescanReportFromLinks`, `ui_buildOutlookEmlFromLinks_v2`

### src/html/ArticleRepository.html (562 lines)
Calls: `ui_getRepoArticles_v1`, `ui_updateRepoArticle_v1`, `ui_deleteRepoArticles_v1`, `ui_manualArchiveArticle_v1`

### src/html/RSSFeeds.html (688 lines)
Calls: `ui_getRssFeeds`, `ui_createRssFeedFromUrl`, `ui_addRssFeed`, `ui_testRssFeed`, `ui_saveRssFeeds`, `ui_deleteRssFeed`, `ui_deleteRssFeeds`, `ui_buildMomKeywordFeeds`, `ui_addBulkFeeds`

### src/html/ThemeRules.html (930 lines)
Calls: `ui_getThemeRules`, `ui_getThemeRuleDropdowns`, `ui_getThemeDistribution`, `ui_saveThemeRules`, `ui_addThemeRule`

### src/html/index.html (462 lines)
Calls: `ui_getAiSettings_v1`, `ui_setAiSettings_v1`, `ui_getPromptDebug_v1`
Includes RawArticles.html, ThemeRules.html, RSSFeeds.html, ArticleRepository.html via `<?!= include() ?>`

### src/html/EmailTemplateBody.html (130 lines)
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
- **Progress tracking**: Long ingest operations use `CacheService` for frontend polling via `ingest_setProgress_()` / `ui_getIngestProgress_v1()`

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
- `CacheService.getScriptCache()` for ephemeral data (progress tracking); max 6hrs TTL, 100KB per key

### AI Provider Integration
- **Gemini**: `https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent`
  - Auth via `x-goog-api-key` header
  - Supports `responseSchema` for structured JSON output
  - Batch requests via `UrlFetchApp.fetchAll()` with sequential fallback
- **OpenAI**: `https://api.openai.com/v1/responses`
  - Auth via `Authorization: Bearer` header
  - Supports `json_schema` response format
  - Batch requests via `UrlFetchApp.fetchAll()` with sequential fallback

## Script Properties (key-value config)

| Property | Purpose | Default |
|----------|---------|---------|
| `AI_PROVIDER` | "gemini" or "openai" | "gemini" |
| `AI_MODEL` | model override | gemini-2.0-flash / gpt-4o-mini |
| `AI_MAX_OUTPUT_TOKENS` | token cap | 600 |
| `GEMINI_API_KEY` | Gemini API key | (required) |
| `OPENAI_API_KEY` | OpenAI API key | (if using openai) |
| `FS_BANNER_FILE_ID` | Drive file ID for email banner image | — |
| `REPO_FOLDER_ID` | Drive folder ID for PDF archive | — |
| `RAW_INGEST_LAST_RUN` | timestamp of last ingest | — |
| `RAW_INGEST_LAST_STATUS` | ok/error | — |

## File-Specific Aliases (backward compatibility)

```
raw_buildLlmArticle_  → buildLlmArticle_  (RawLlmSearch.gs)
raw_buildLlmPrompt_   → buildLlmPrompt_   (RawLlmSearch.gs)
raw_buildLlmScorePrompt_ → buildLlmPrompt_ (RawLlmSearch.gs)
```

Note: Previously many alias wrappers existed (ingest_normalizeLink_, feeds_normalizeLink_,
normalizeUrlKey_, rpt_headerMap_, rpt_safeDateMs_, rpt_isLlmRecommended_,
raw_isLlmRecommended_, matchMeta_, feeds_safeParseJsonObject_, rss_normalizeHeader_,
rss_clampInt_, rss_getSpreadsheetSafe_). These were removed and call sites updated to use
the canonical functions directly from Config.gs / StorageRepo_Sheets.gs / AIService.gs.

## Legacy / Archive

- `archive/Picks_UI_and_Scoring` (no .gs extension) — archived scoring module, not loaded by GAS
  - Only `sc_getConfigSafe_()` is referenced from AIService.gs as fallback
- `ExecutiveSummary.gs` — removed from codebase (previously generated executive summaries from Weekly Picks via Gemini)
