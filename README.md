# HorizonScanner (FutureScans)

A Google Apps Script system for RSS-based horizon-scanning of workforce and workplace policy news. Built for the Ministry of Manpower (MOM) Singapore. Runs as a GAS web app backed by a Google Spreadsheet.

---

## Table of Contents

1. [Initial Setup](#initial-setup)
2. [Daily Workflow (5 Steps)](#daily-workflow-5-steps)
3. [Step-by-Step Guide](#step-by-step-guide)
   - [RSS Feed Management](#1-rss-feed-management)
   - [Theme Rules Configuration](#2-theme-rules-configuration)
   - [Article Ingestion](#3-article-ingestion)
   - [LLM Scoring & Ranking](#4-llm-scoring--ranking)
   - [Browsing & Filtering Articles](#5-browsing--filtering-articles)
   - [Report Generation](#6-report-generation)
4. [How LLM Scoring Works](#how-llm-scoring-works)
   - [Scoring Dimensions](#scoring-dimensions)
   - [Gate Conditions](#gate-conditions)
   - [Recommendation Thresholds](#recommendation-thresholds)
   - [Full vs Score-Only Mode](#full-vs-score-only-mode)
   - [Ingest Pre-Filter](#ingest-pre-filter)
5. [Customizing Scoring](#customizing-scoring)
   - [Custom Prompts](#custom-prompts)
   - [ScoringConfig Sheet](#scoringconfig-sheet)
   - [PromptConfig Sheet](#promptconfig-sheet)
6. [AI Provider Configuration](#ai-provider-configuration)
7. [Daily Ingest Trigger](#daily-ingest-trigger)
8. [Spreadsheet Layout](#spreadsheet-layout)
9. [Troubleshooting](#troubleshooting)

---

## Initial Setup

### 1. Deploy the web app

Open the Apps Script editor (`script.google.com`) for this project and deploy as a web app. The `doGet()` function in `UI.gs` serves the frontend. Ensure the `SPREADSHEET_ID` constant in `UI.gs` points to your spreadsheet.

### 2. Configure an AI provider

Go to **Apps Script → Project Settings → Script Properties** and set at minimum:

| Property | Purpose | Example |
| --- | --- | --- |
| `AI_PROVIDER` | Active provider (`gemini` or `openai`) | `gemini` |
| `GEMINI_API_KEY` | Gemini API key (required if using Gemini) | `AIza...` |
| `OPENAI_API_KEY` | OpenAI API key (required if using OpenAI) | `sk-...` |

You can also configure the provider from the **Settings** tab in the web app UI.

### 3. Add RSS feeds

Open the web app and go to the **RSS Feeds** tab. Use the AI discovery feature to add feeds by pasting a website URL, or add them manually. See [RSS Feed Management](#1-rss-feed-management) below.

### 4. Create theme rules

Go to the **Theme Rules** tab and add rules that define which topics you care about. Each rule has a theme, point of interest, and keywords. See [Theme Rules Configuration](#2-theme-rules-configuration) below.

### 5. Install the daily trigger

In the spreadsheet, go to **HorizonScanner → Install daily raw ingest trigger**. This schedules automatic daily ingestion at midnight (Singapore time). See [Daily Ingest Trigger](#daily-ingest-trigger) below.

---

## Daily Workflow (5 Steps)

Once set up, the day-to-day workflow is:

1. **Ingest** — Click "Daily Search and Prune" in the All Articles tab (or let the automatic trigger run overnight).
2. **Review** — Scan the All Articles tab. Use filters (date, theme, "LLM recommended only") to focus on the most relevant articles.
3. **Select** — Check the boxes on 3–5 articles you want to include in the weekly report.
4. **Preview** — Click "Generate report preview" to see the formatted output.
5. **Download** — Click "Download .eml" to get an Outlook-compatible email file. Open it in your email client, review, and send.

---

## Step-by-Step Guide

### 1. RSS Feed Management

The **RSS Feeds** tab manages all your news sources.

#### Adding feeds with AI discovery
1. Open the **"+ Add New Feed"** panel.
2. Paste a website URL (e.g., `https://www.straitstimes.com`).
3. Optionally enter a source name (auto-derived from the URL if left blank).
4. Click **"Discover & Add"**.
5. The AI analyzes the homepage, finds RSS/Atom endpoints, and adds them to your sheet.

#### Adding feeds manually
- Click **"+ Add New Feed"** and leave the URL blank to create an empty row.
- Fill in Source, Feed URL, Tags, Notes, and Active status, then save.

#### MOM Keyword Feeds Builder
A built-in tool for generating Google News RSS feeds filtered by topic:
1. Open the **"MOM Keyword Feeds Builder"** panel.
2. Enter keywords (comma-separated), e.g., `Singapore workforce, labour market, upskilling`.
3. Select a freshness window (past day / week / month).
4. Click **"Generate Feeds"** to see a table of generated feeds.
5. Select the feeds you want and click **"+ Add Selected to Sheet"**.

#### Testing feeds
- Click the **"Test"** button next to any feed to verify it returns valid RSS/Atom content.
- Shows item count, latest date, and validation status.

#### Managing feeds
- **Search**: Filter across source, URL, tags, and notes.
- **Group View**: Feeds are grouped by source; collapse/expand as needed.
- **Enable/Disable**: Toggle individual feeds or entire source groups.
- **Delete**: Remove individual feeds or entire groups.
- **Save All**: Persist all edits back to the sheet.

---

### 2. Theme Rules Configuration

The **Theme Rules** tab controls how articles are categorized during ingestion.

#### What are theme rules?
Each rule defines a **Theme** (broad category like "Workforce" or "Skills"), a **Point of Interest** (sub-category like "Jobs/Employment"), and **Keywords** that trigger matching. Articles whose title or description contain these keywords are tagged with the corresponding theme and POI.

#### Adding a rule
1. Click **"Add row"**.
2. Fill in:
   - **Theme** — e.g., "Workforce"
   - **POI** — e.g., "Jobs/Employment"
   - **Keywords** — comma or newline-separated terms (supports wildcards: `upskill*`)
   - **Exclude Keywords** — terms that prevent a match (e.g., `sports`)
   - **Active** — toggle on/off
3. Click **"Save changes"**.

#### Keyword editor
Click **"Edit"** next to the keyword column to open an advanced editor with tools for deduplication, sorting, trimming blanks, and converting between formats.

#### Theme distribution
A bar chart shows the count and percentage of articles per theme. If any theme exceeds 40%, consider refining that rule's keywords to avoid over-matching.

---

### 3. Article Ingestion

The **All Articles** tab is where you trigger ingestion and view results.

#### Manual ingestion options

| Button | What it does |
| --- | --- |
| **Daily Search and Prune** | Fetches the past 7 days from all active feeds, prunes old articles, and runs AI scoring on new ones. This is the recommended daily action. |
| **Fresh Search** | Clears all existing articles, clears the AI cache, and ingests the past 7 days from scratch. Useful after major rule changes. |
| **Re-read All Articles** | Keeps all articles but clears AI scores and re-scores everything. Useful after updating the scoring prompt. |

Extended time windows (14-day, 30-day, all) are available through additional UI options or the spreadsheet menu.

#### What happens during ingestion
1. All active RSS feeds are fetched in parallel (batches of 15, 15-second timeout each).
2. RSS/Atom XML is parsed (up to 80 items per feed).
3. Each article is matched against your theme rules by keywords.
4. Duplicate articles (by URL or title) are skipped.
5. Borderline matches can optionally be enriched by fetching the full article text.
6. An optional AI pre-filter checks whether articles meet editorial standards.
7. Passing articles are written to the Raw Articles sheet.

#### Progress tracking
A live progress indicator shows the current phase (fetching, parsing, filtering, writing) while ingestion runs.

---

### 4. LLM Scoring & Ranking

After ingestion, articles can be scored by AI to prioritize the most relevant ones.

#### What the AI evaluates
- **Gate check**: Does the article meet minimum relevance? (publish / maybe / skip)
- **Score**: 0–100 numeric relevance score
- **Recommendation**: publish, maybe, or skip
- **Summary**: AI-generated 60–80 word summary
- **Reasons**: Why the article received its score

#### Automatic scoring
When you run "Daily Search and Prune" or "Fresh Search," new articles are automatically scored in parallel batches.

#### Manual scoring
- Click the **"Refresh scores"** button on an individual article card to re-score just that article.
- Use **"Re-read All Articles"** in the Actions section to re-score everything.

#### Custom prompts
Open the **"LLM debug prompt tools"** collapsible panel to override the scoring prompt for a run — for example, adding "focus on wage policies" to customize what the AI prioritizes. Click "Use default prompt" to reset.

---

### 5. Browsing & Filtering Articles

The **All Articles** tab provides a card-based interface for reviewing articles.

#### Search
Type in the search box to filter across title, link, source, theme, POI, and keywords. Press Enter or click "Apply."

#### Filters (collapsible drawer)
- **Date range**: From/To date pickers, plus quick buttons ("Today", "14d").
- **Sort**: By date (newest/oldest), source, theme, POI, title, or LLM score (high to low).
- **Theme / POI / Source**: Type and click "+" to add filter chips; click "x" to remove.
- **Keywords**: Include (match ANY or ALL) and exclude terms.
- **LLM Recommended Only**: Checkbox to show only articles with publish/maybe recommendations.

#### Pagination
Choose a page size (fit screen, 25, 50, 100, 200, 500) and navigate with Prev/Next buttons.

#### Article cards
Each card shows the article title (clickable link), date, source, theme, POI, keyword tags, thumbnail image, LLM score badge, and a selection checkbox. Click a card to open a detail panel on the right.

#### Adding a custom article
Click **"+ Custom Article"** at the top right, enter a URL (and optionally theme, POI, keywords), and click "Add Article." The system fetches metadata from the URL and adds it to the sheet.

---

### 6. Report Generation

The report builder is integrated into the **All Articles** tab.

#### Building a report
1. **Select articles**: Click checkboxes on individual cards, or click "Select page" to select all visible cards. 3–5 articles is recommended.
2. **Preview**: Click **"Generate report preview"** to see the formatted report in an inline panel.
3. **Download .eml**: Click **"Download .eml"** to get an Outlook-compatible email file containing:
   - Subject line: "FutureScans@MOM: Week of [date]"
   - Formatted article summaries with AI-generated relevance text
   - Banner image (if configured via the `FS_BANNER_FILE_ID` script property)
   - PDF attachments of each article (optional)
4. **Open in Outlook**: Double-click the .eml file to open it in your email client. Review, edit if needed, and send.

#### Approved picks
The system also checks for pre-approved articles from:
- The LLM scoring cache (articles marked as "publish")
- The Weekly Picks sheet (manually curated fallback)

---

## How LLM Scoring Works

Each article is evaluated by the AI against editorial criteria designed for horizon-scanning of international workforce and workplace policy news. The system uses a gate-then-score approach: articles must first pass a set of gate conditions, then receive a numeric score across multiple dimensions.

### Scoring Dimensions

Articles are scored on 6 dimensions that sum to a maximum of 100 points:

| Dimension | Max Score | What it measures |
| --- | --- | --- |
| **International Learning** | 20 | Transferable programmes, schemes, or policies from other economies |
| **Novelty & Trends** | 25 | Genuinely new trends, models, or emerging issues (scores low for well-trodden ground) |
| **Thought Leadership** | 15 | Innovative original analysis or fresh perspective |
| **Research & Evidence** | 20 | Substantial, credible research findings |
| **Comparative Insights** | 10 | Meaningful cross-country or cross-sector comparison |
| **Source Credibility** | 10 | Reliability and authority of the source |

### Gate Conditions

An article must pass **all** of these gate checks before it can receive a "publish" or "maybe" recommendation:

1. **Topic relevance >= 2** (on a 0–3 scale where 0 = unrelated, 1 = tangential, 2 = clearly relevant, 3 = strongly central).
2. **Not primarily unrelated content** — filters out politics, celebrity gossip, stock/earnings-only reports, and generic self-help.
3. **Has substance** — at least one of: actionable policy lever, credible evidence, genuine insight, or clear policy implication.
4. **AI articles must have workforce implications** — AI/tech articles are only kept if they include concrete workforce, workplace, or policy implications (not just product announcements or hype).
5. **Not primarily Singapore domestic news** — the scanner seeks international/overseas articles. Singapore-focused domestic announcements fail this gate. Exception: articles comparing Singapore with other countries as part of broader international analysis may pass.

If any gate fails, the article is automatically recommended as "skip" regardless of its dimension scores.

### Recommendation Thresholds

| Recommendation | Condition |
| --- | --- |
| **publish** | All gates pass AND (score >= 65, OR any single dimension is outstanding — near its maximum) |
| **maybe** | All gates pass AND score is 45–64 |
| **skip** | Any gate fails, OR score is below 45 |

Score ranges at a glance:
- **65–100**: Strong relevance. Recommended for the weekly report.
- **45–64**: Moderate relevance. Worth a second look.
- **0–44**: Below threshold. Filtered out.

### Full vs Score-Only Mode

The system has two scoring modes:

**Full mode** (used for detailed ranking in the All Articles tab):
- Returns all 6 dimension scores, gate results, article type classification, an 80–90 word summary with bolded key phrases, relevance statement, and up to 5 bullet-point reasons for the score.
- Sends up to 6,000 characters of article text to the AI.

**Score-only mode** (used for fast pre-filtering during ingestion):
- Returns only `gate_pass`, `final_score`, `recommendation`, and `article_type`.
- Sends up to 1,200 characters of article text.
- Much faster — used to quickly weed out irrelevant articles before they reach the full scoring pipeline.

### Ingest Pre-Filter

During article ingestion, an optional early gate check runs **before** full scoring. The AI is asked a simple YES/NO question: does this article relate to workforce, workplace, employment, labour policy, skills, industrial relations, occupational safety, or labour market trends?

This catches cases where keyword matching produces false positives — for example, "training" in a sports context, or "union" referring to a political union rather than a trade union.

The pre-filter **fails open**: if the AI errors out or times out, all articles in the batch are kept. This conservative approach ensures no relevant articles are accidentally dropped.

---

## Customizing Scoring

### Custom Prompts

The **All Articles** tab has an **"LLM debug prompt tools"** collapsible panel where you can override the scoring prompt for a given run. For example, you might add:

> "Focus especially on wage policy and minimum wage developments this week."

This appended instruction biases the AI toward your current editorial priorities without changing the underlying scoring dimensions. Click **"Use default prompt"** to reset to the standard editorial criteria.

### ScoringConfig Sheet

The **ScoringConfig** sheet holds a JSON configuration that controls keyword-based weighting across 12 groups:

| Group | Default Weight | What it covers |
| --- | --- | --- |
| policy | 3 | Bills, acts, regulations, guidelines, frameworks |
| programme | 2 | Grants, schemes, pilots, initiatives |
| leadership | 2 | Leadership and agency signals |
| labourMarket | 2 | Wages, jobs, hiring, layoffs, unemployment |
| skills | 2 | Training, reskilling, upskilling |
| industrialRelations | 2 | Unions, collective bargaining, industrial action |
| evidence | 2 | Research, surveys, studies |
| institutions | 1 | Mentions of ILO, OECD, World Bank, etc. |
| emergingTrends | 2 | Automation, gig work, hybrid work, future of work |
| foresight | 3 | Forecasts, scenarios, long-range planning |
| aiContext | 1 | AI/GenAI mentions (kept low to avoid hype bias) |
| keywordDensity | 1 | Raw keyword count (kept low — substance over repetition) |

The config also includes:
- **topN**: Maximum articles to return (default 15)
- **minScore**: Minimum score threshold (default 8)
- **capPerTheme / capPerPOI / capPerSource**: Limits to ensure diversity in results (defaults: 3 / 3 / 2)

You can edit this JSON directly in the ScoringConfig sheet, or use the AI-generated config feature in the Settings tab — describe your editorial priorities in plain language and the system generates a matching configuration.

### PromptConfig Sheet

The **PromptConfig** sheet provides two customization fields:
- **A2 (persona)**: The editorial voice or perspective the AI should adopt when scoring.
- **B2 (weekly_instructions)**: Specific focus areas or priorities for the current week.

These fields let you steer the AI's editorial judgment without modifying code.

---

## AI Provider Configuration

Configure the AI provider from the **Settings** tab in the web app, or via Script Properties.

| Property | Purpose | Example |
| --- | --- | --- |
| `AI_PROVIDER` | Active provider (`gemini` or `openai`) | `gemini` |
| `AI_MODEL` | Optional shared model override | `gpt-4o-mini` |
| `GEMINI_API_KEY` | Gemini API key | `AIza...` |
| `OPENAI_API_KEY` | OpenAI API key | `sk-...` |
| `GEMINI_MODEL` | Optional Gemini-specific override | `gemini-2.0-flash` |
| `OPENAI_MODEL` | Optional OpenAI-specific override | `gpt-4o-mini` |
| `AI_MAX_OUTPUT_TOKENS` | Optional global cap for max output tokens | `600` |

Defaults are `gemini-2.0-flash` for Gemini and `gpt-4o-mini` for OpenAI, with a 600-token output cap. Switch providers by changing `AI_PROVIDER` — no code changes needed.

### Settings tab (web app)
- **Provider dropdown**: Select "Gemini" or "ChatGPT (OpenAI)."
- **Model dropdown**: Populated based on the selected provider. Leave blank for the default.
- Click **"Save"** to persist.

---

## Daily Ingest Trigger

Raw article ingestion can run automatically on a daily schedule.

### Setting up the trigger
1. Open the spreadsheet.
2. Go to **HorizonScanner → Install daily raw ingest trigger**.
3. Authorize when prompted (first time only).

The trigger runs at midnight Singapore time, fetching the past 7 days of articles and pruning articles older than the retention window.

### Checking trigger status
Use **HorizonScanner → Check raw ingest trigger status** to verify the trigger is installed and see the last run time and status.

### Running manually
Use **HorizonScanner → Run daily raw ingest now** to trigger a run on demand.

---

## Spreadsheet Layout

The system uses the following sheets as its database:

### Raw Articles
| Column | Content |
| --- | --- |
| A | Title |
| B | Link |
| C | Date |
| D | Source |
| E | Theme |
| F | Point of Interest |
| G | Matching Keywords |
| H+ | LLM Score, LLM Recommendation, LLM Summary, LLM Reasons (added dynamically) |

### RSS Feeds
| Column | Content |
| --- | --- |
| A | Source |
| B | Feed URL |
| C | Tags |
| D | Notes |
| E | Active (checkbox) |

### ThemeRules (data starts at row 5)
| Column | Content |
| --- | --- |
| A | Theme |
| B | POI (Point of Interest) |
| C | Keywords (comma-separated) |
| D | Active (boolean) |
| E | Exclude Keywords |

### Other sheets
| Sheet | Purpose |
| --- | --- |
| Weekly Picks | Curated articles for the weekly report |
| ScoringConfig | JSON scoring weights and rules |
| PromptConfig | AI persona and weekly instructions |
| Feed Discovery | Homepage URLs and discovered feeds |
| Raw LLM Rank Cache | Cached LLM scoring results |
| Raw LLM Rank Progress | Batch scoring progress state |
| Raw LLM Rank Meta | Metadata for LLM rank cache |

---

## Troubleshooting

| Problem | Solution |
| --- | --- |
| No articles appear after ingestion | Check that at least one RSS feed is active and theme rules are configured with keywords. |
| LLM scoring never completes | Verify your AI provider settings and API key in Script Properties. |
| "Trigger install failed" | The trigger may already exist. Use "Check raw ingest trigger status" to verify, or delete it from the Apps Script Triggers page and reinstall. |
| Articles not matching expected keywords | Check the Theme Distribution panel. If one theme dominates (>40%), refine its keywords or add exclude keywords. |
| Feed test shows "Not a valid feed" | The URL may point to an HTML page, not an RSS endpoint. Use AI discovery to find the correct feed URL. |
| Report preview has missing images | Some images may be behind paywalls. The system tries proxy fallback but some sites block all access. |
| 6-minute execution timeout | Large ingestion runs may hit the GAS time limit. Use shorter time windows (daily instead of 30-day) or reduce the number of active feeds. |
