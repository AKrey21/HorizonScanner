# FutureScans@MOM

Google Apps Script web app for sourcing, scoring, curating, and reporting news articles for the FutureScans workflow.

## What It Does

The app brings together five main areas:

- Raw Articles: ingest RSS content, dedupe, prune older rows, run LLM scoring, and review article candidates.
- Theme Rules: maintain the topic/rule logic used to match articles to MOM-relevant themes.
- RSS Feeds: manage source feeds and generate keyword-based Google News feed variants.
- Repository: archive articles from sent reports and manage PDF/export actions.
- Reports: generate FutureScans-style previews and Outlook `.eml` drafts from selected links.

## Repo Structure

- [`core/Config.js`](/c:/Users/aaron/Desktop/FutureScans/core/Config.js): shared constants, helpers, sheet names, archive defaults.
- [`core/StorageRepo_Sheets.js`](/c:/Users/aaron/Desktop/FutureScans/core/StorageRepo_Sheets.js): sheet storage helpers for raw articles, feeds, rules, and repository data.
- [`ui/UI.js`](/c:/Users/aaron/Desktop/FutureScans/ui/UI.js): main Apps Script UI/backend entry points exposed to the frontend.
- [`html/index.html`](/c:/Users/aaron/Desktop/FutureScans/html/index.html): web app shell and tab layout.
- [`html/RawArticles.html`](/c:/Users/aaron/Desktop/FutureScans/html/RawArticles.html): raw article review UI.
- [`html/ThemeRules.html`](/c:/Users/aaron/Desktop/FutureScans/html/ThemeRules.html): theme rules management UI.
- [`html/RSSFeeds.html`](/c:/Users/aaron/Desktop/FutureScans/html/RSSFeeds.html): feed management UI.
- [`html/ArticleRepository.html`](/c:/Users/aaron/Desktop/FutureScans/html/ArticleRepository.html): archived article repository UI.
- [`services/`](/c:/Users/aaron/Desktop/FutureScans/services): ingest, AI, feed discovery, scraping, and LLM ranking services.
- [`report/`](/c:/Users/aaron/Desktop/FutureScans/report): report preview, email, PDF, and topic-building logic.

## Sheets Used

Defined in [`core/Config.js`](/c:/Users/aaron/Desktop/FutureScans/core/Config.js):

- `ThemeRules`
- `RSS Feeds`
- `Raw Articles`
- `Weekly Picks`
- `Article Repository`

## Runtime / Deployment

- Runtime: Google Apps Script `V8`
- Time zone: `Asia/Singapore`
- Web app executes as: `USER_DEPLOYING`
- Web app access: `ANYONE`
- Required scopes are defined in [`appsscript.json`](/c:/Users/aaron/Desktop/FutureScans/appsscript.json)

## Local Workflow

This repo is managed with `clasp`.

Common commands:

```powershell
clasp status
clasp pull
clasp push
clasp open
```

Note:

- `clasp push` pushes the tracked Apps Script project files, not just a single edited file.

## Required Script Properties

At minimum, configure the AI provider you plan to use:

- `GEMINI_API_KEY`
- `OPENAI_API_KEY`

Common optional properties used by the app:

- `AI_PROVIDER`
- `AI_MODEL`
- `GEMINI_MODEL`
- `OPENAI_MODEL`
- `AI_TEXT_MODEL`
- `AI_MAX_OUTPUT_TOKENS`
- `REPO_FOLDER_ID`
- `SCRAPE_KEY`
- `SCRAPING_API_PROVIDER`
- `DEMO_MODE`

The code reads these mainly in:

- [`services/AIService.js`](/c:/Users/aaron/Desktop/FutureScans/services/AIService.js)
- [`services/articlefetch.js`](/c:/Users/aaron/Desktop/FutureScans/services/articlefetch.js)
- [`ui/UI.js`](/c:/Users/aaron/Desktop/FutureScans/ui/UI.js)

## Ingest Behavior

The current live ingest flow is driven by [`services/IngestService.js`](/c:/Users/aaron/Desktop/FutureScans/services/IngestService.js).

Current operational defaults:

- Daily ingest looks back `7` days.
- Daily prune removes raw articles older than `7` days.
- A daily trigger is installed for `12:00`.
- New daily imports can trigger LLM scoring for newly added articles.

Important note:

- [`core/Config.js`](/c:/Users/aaron/Desktop/FutureScans/core/Config.js) still contains `const INGEST_PRUNE_DAYS = 14`, but current ingest behavior in [`services/IngestService.js`](/c:/Users/aaron/Desktop/FutureScans/services/IngestService.js) is `7` days. Treat `IngestService.js` as the current source of truth until the constants are aligned.

## Main User Flows

### Raw Articles

- Run daily search and prune.
- Run fresh search for the last 7 days.
- Re-score or re-read articles with LLM assistance.
- Filter and review article candidates before reporting.

### Reports

- Build FutureScans preview HTML from article links.
- Generate Outlook `.eml` drafts.
- Pull approved picks from LLM cache or `Weekly Picks`.
- Optionally generate PDFs for archived/report items.

### Repository

- Store archived report articles.
- Export filtered CSVs.
- Generate PDFs in bulk.
- Use a Drive folder configured through `REPO_FOLDER_ID` or the default repo folder constant.

## Recommended Improvements

Good next cleanup items for the codebase/docs:

- Align the stale `INGEST_PRUNE_DAYS = 14` constant in [`core/Config.js`](/c:/Users/aaron/Desktop/FutureScans/core/Config.js) with the active `7-day` ingest behavior.
- Add a short setup checklist for first-time deployment, including spreadsheet ID, script properties, and web app deployment steps.
- Add screenshots or a short walkthrough of the five tabs if this will be handed to someone new.
- Document the expected spreadsheet schema in more detail if onboarding other maintainers.
