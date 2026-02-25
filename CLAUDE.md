# HorizonScanner — Codebase Guide

Google Apps Script (V8) system for RSS-based horizon-scanning of workforce/workplace policy news.
Built for Ministry of Manpower (MOM) Singapore. Runs as a GAS web app + spreadsheet add-on.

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

## Key Sheets (Google Sheets as database)

| Sheet | Purpose |
|-------|---------|
| `ThemeRules` | Theme/POI/Keywords/Exclude rules (data starts row 5, col E = exclude keywords) |
| `RSS Feeds` | Feed URLs with Active checkbox |
| `Raw Articles` | Ingested articles (title, link, date, source, theme, POI, keywords) |
| `Weekly Picks` | Curated articles for weekly report |
| `Executive Summary` | AI-selected top 3-5 articles |
| `ScoringConfig` | JSON scoring weights/rules |
| `PromptConfig` | AI persona + weekly instructions |

## Shared Helpers (Config.gs)

- `normalizeLink_(url)` — canonical URL normalizer (https, no trailing slash, no hash)
- `headerMap_(headerRow)` — header row → `{key: 1-based-col-index}`
- `isLlmRecommended_(llm)` — check if LLM says publish/maybe
- `safeDateMs_(v)` — safe date-to-ms parser
- `safeParseJsonObject_(text)` — lenient JSON parser (handles markdown fences)

## File-specific aliases (delegate to shared helpers)

Many files have prefixed aliases for backward compatibility:
- `ingest_normalizeLink_` → `normalizeLink_`
- `feeds_normalizeLink_` → `normalizeLink_`
- `normalizeUrlKey_` → `normalizeLink_`
- `rpt_headerMap_` / `rpt_safeDateMs_` / `rpt_isLlmRecommended_` → shared versions
- `raw_isLlmRecommended_` → `isLlmRecommended_`

## LLM Prompt System (RawLlmSearch.gs)

Single prompt core (`LLM_GUIDE_CORE`) assembled into 3 variants:
- `WEEKLY_PICKS_LLM_GUIDE_TEXT` = core + writing rules + full schema
- `RAW_LLM_GUIDE_TEXT` = same as weekly picks (identical)
- `RAW_LLM_SCORE_ONLY_GUIDE_TEXT` = core + minimal schema (gate_pass, score, recommendation)

## AI Provider Config (Script Properties)

- `AI_PROVIDER`: "gemini" (default) or "openai"
- `AI_MODEL`: model override (default: gemini-2.0-flash / gpt-4o-mini)
- `AI_MAX_OUTPUT_TOKENS`: token limit override
- `GEMINI_API_KEY` / `OPENAI_API_KEY`: API keys

## Important Constants

- `SPREADSHEET_ID` (UI.gs) — Google Sheet ID
- `THEME_RULES_START_ROW = 5` — ThemeRules data starts at row 5
- `INGEST_PRUNE_DAYS = 14` — raw article retention
- `ING_CFG` (IngestService.gs) — ingest tuning (batch size, timeouts, max entries, enrichment, LLM pre-filter)
- `SCORING_GROUP_KEYS` (AIService.gs) — scoring config group names (policy, programme, etc.)

## Legacy / Archive

- `Picks_UI_and_Scoring` (no .gs extension) — archived scoring module, not loaded by GAS
  - Only `sc_getConfigSafe_()` is referenced from AIService.gs as fallback
