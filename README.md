# FutureScans@MOM

Google Apps Script web app for sourcing, scoring, curating, and reporting news articles for the FutureScans workflow.

## What It Does

The app brings together five main areas:

- Raw Articles: ingest RSS content, dedupe, prune older rows, run LLM scoring, and review article candidates.
- Theme Rules: maintain the topic/rule logic used to match articles to MOM-relevant themes.
- RSS Feeds: manage source feeds and generate keyword-based Google News feed variants.
- Repository: archive articles from sent reports and manage PDF/export actions.
- Reports: generate FutureScans-style previews and Outlook `.eml` drafts from selected links.

## How to Duplicate This App

The fastest way to set up your own instance is to copy the Google Sheet directly — this carries over both the sheet structure and all the Apps Script code.

> **Note:** The GitHub repo serves as the technical reference and source of truth for the codebase. The Google Sheet copy is the fastest way to get started.

### Steps

1. **Get the Google Sheet** — The owner shares the Google Sheet link. Open it and go to **File → Make a copy**. This gives you your own independent copy of the sheet and all the Apps Script code under your own Google account.

2. **Add your API keys** — In your copied sheet, go to **Extensions → Apps Script → Project Settings → Script Properties** and add your own keys. API tokens are not included in the template — you will need to provide your own.
   - `GEMINI_API_KEY` or `OPENAI_API_KEY` (required — at least one AI provider)
   - `AI_PROVIDER` (optional — defaults to `gemini`)

3. **Set up Google Drive folder** — Create a folder in your Google Drive for PDF exports. Copy the folder ID from the URL and add it as `REPO_FOLDER_ID` in Script Properties.

4. **Deploy the web app** — In the Apps Script editor: **Deploy → New deployment → Web app**. Set "Execute as" to yourself and "Who has access" to your preference.

### What's Included in the Template

The Google Sheet comes with starter data that you should adjust to fit your needs:

- **RSS Feeds** — We've included some feeds to get started. Feel free to add, remove, or replace them with sources relevant to your domain.
- **Theme Rules** — These are keyword-based filters that determine which articles are relevant. Adjust them to match the topics your team cares about.
- **Prompts** — Two prompts are included: (1) article scoring and (2) email report layout. Edit these to match your editorial criteria and reporting style.
- **API tokens** — Not included. Add your own (see step 2).

> **Important:** Do not download the Google Sheet as `.xlsx` — Excel exports strip out all Apps Script code. You must use **File → Make a copy** within Google Sheets.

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
