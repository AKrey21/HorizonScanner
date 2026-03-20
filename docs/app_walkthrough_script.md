# FutureScans@MOM — App Walkthrough Script

**Total time:** ~20 minutes
**Audience:** Stakeholders, new team members, or demo attendees
**Prerequisites:** App is deployed and accessible via web app URL; RSS feeds and theme rules are already configured with sample data; a recent ingest has been run so Raw Articles has content.

---

## 1. Opening & App Overview (~2 min)

**Open the web app URL in Chrome.**

> "This is FutureScans — our horizon-scanning tool for workforce and workplace policy news. It automatically finds, scores, and summarises articles from 50+ news sources every day, so our team can produce executive briefings in minutes instead of hours."

**What to show:**
- The app shell: dark blue theme, "FutureScans@MOM (Alpha)" branding in the sidebar
- The four main tabs in the left nav: **All Articles**, **Theme Rules**, **RSS Feeds**, **Repository**
- The **Settings** section at the bottom of the sidebar

**Quick Settings look:**
1. Click **Settings** in the sidebar
2. Point out the AI provider toggle (Gemini vs OpenAI) and model selector
3. Mention: "We can switch AI providers with one click — currently using Gemini 2.0 Flash"

> "Let me walk you through the pipeline — from where articles come from, to how they end up in an executive email."

---

## 2. RSS Feeds Tab (~3 min)

> "First stop: where do the articles come from?"

1. Click **RSS Feeds** in the sidebar
2. Show the feed list — feeds are **grouped by source** (e.g., The Straits Times, CNA, Reuters)
3. Scroll through to show the volume: "We monitor 50+ RSS feeds across local and international sources"

**What to show:**
- Source groupings with collapsible headers
- Per-feed columns: Source, Feed URL, Tags, Notes, Active toggle
- The group-level controls: Enable All / Disable All

**Demo — Add a new feed:**
1. Open the **"Add New Feed"** panel at the top
2. Paste a site URL (e.g., `straitstimes.com`)
3. Click **"Discover & Add"**
4. Explain: "The AI scans the homepage, finds all available RSS feeds, validates them, and adds the working ones automatically"
5. Show the result — new feeds appear in the table

**Demo — Test a feed:**
1. Click the **Test** button on any feed
2. Show the result: item count, latest article date, feed status

> "We also have a keyword feed builder — it generates Google News search feeds for specific topics like 'retrenchment' or 'foreign workers' across all our active domains."

**Point out** the MOM Keyword Feeds panel (no need to demo unless time permits).

---

## 3. Theme Rules Tab (~3 min)

> "Next: how do we decide which articles matter? That's what Theme Rules do."

1. Click **Theme Rules** in the sidebar
2. Show the **Theme Distribution** panel at the top — colour-coded bars showing article counts per theme

**What to show:**
- The distribution chart: "This tells us at a glance how articles are spread across our themes"
- The warning indicator if any theme exceeds 40%

**Walk through a rule row:**
1. Point out the structure: **Theme** → **Point of Interest** → **Keywords** → **Exclude Keywords** → **Active** toggle
2. Example: Theme = "AI / Automation", POI = "Workforce Impact", Keywords = "artificial intelligence, automation, ChatGPT, upskill*"
3. Explain: "When an article matches these keywords, it gets tagged with this theme and point of interest"

**Demo — Open keyword modal:**
1. Click the **Edit** button on any rule's keywords
2. Show the two tabs: **Include Keywords** and **Exclude Keywords**
3. Show the utility tools: Deduplicate, Sort A-Z, Trim blanks
4. Explain exclude keywords: "If 'training' is too broad and pulls in sports articles, we add 'sports' as an exclude keyword"

> "Rules are the brain of the matching system. Get these right, and the daily ingest surfaces exactly what you need."

---

## 4. Raw Articles Tab — The Main Workspace (~5 min)

> "Now the core of the app — this is where everything comes together."

1. Click **All Articles** in the sidebar
2. Let the article cards load — point out the grid layout

**What to show:**
- **Article cards**: each card shows the title, source, publication date, theme badge, OG image, and LLM score
- **Score badges** (top-right of each card): colour-coded by score range
- **LLM recommendation badges** in the footer: green "publish", yellow "maybe", grey "skip"
- **Summary text** below the title (AI-generated, truncated)

**Walk through a single card:**
1. Point to a high-scoring article
2. Identify: title, source, date, theme badge (blue), source badge (teal), score badge
3. Show the AI summary snippet

**Demo — Open article detail:**
1. Click a card's title to open the **detail modal**
2. Walk through: full title, source, publish date, matched theme/POI, keywords
3. Show the LLM section: score, recommendation (publish/maybe/skip), full summary, reasoning bullets
4. Explain: "The AI reads the article and scores it across multiple dimensions — policy relevance, Singapore context, executive value"

**Demo — Filters:**
1. Click **"Filters & Sort"** to expand the filter drawer
2. Show sort options — default is LLM Score (highest first)
3. Add a theme filter chip (e.g., "AI / Automation")
4. Toggle **"LLM recommended only"** — the grid updates to show only publish/maybe articles
5. Use the **smart search** bar — type a keyword and show fuzzy matching

> "With 200+ articles ingested weekly, filters and AI scoring make it possible to zero in on the 5-10 that matter most."

**Demo — Run an ingest** (optional, takes ~2-3 min):
1. Click **Actions** dropdown → **"Daily Search & Prune"**
2. Show the **progress overlay**: phase indicator, progress bar, elapsed time
3. Narrate the phases: "It's fetching RSS feeds... parsing entries... matching keywords... deduplicating... now the AI is scoring each article"
4. When complete, show the updated article count

> "This runs automatically every day, but you can trigger it manually anytime."

---

## 5. Report Builder (~4 min)

> "This is the payoff — turning scored articles into an executive briefing."

**Still on the Raw Articles tab:**

1. Scroll down and expand the **Report Builder** section (or point out it's already visible)
2. Explain: "We select the top articles, and the app generates a polished email with AI summaries and PDF attachments"

**Demo — Select articles:**
1. Click the **checkbox** on 3-5 high-scoring articles
2. Show the **selection badges** appearing on cards (numbered: 1, 2, 3...)
3. Show the **selection list** in the Report Builder panel — numbered, with article titles
4. Demo **reordering**: use the up/down arrows to change article order
5. Mention the **link override** feature (clipboard icon): "If the original URL is paywalled, we can swap in a cached version"

**Demo — Generate preview:**
1. Click **"Generate preview"**
2. Wait for the preview to render in the inline iframe (~30-60 seconds)
3. Walk through the preview:
   - FutureScans banner at the top
   - Each article as a topic block: coloured header bar, title, AI relevance statement, AI summary with bold key phrases, article image, "Read more" link
   - Alternating colours (orange / blue) for visual distinction

> "Every summary is AI-generated — a 30-word relevance statement and an 80-word executive summary highlighting the key points."

**Demo — Download email:**
1. Check the **"Save to repo"** checkbox
2. Click **"Download .eml"**
3. Explain: "This generates an Outlook-compatible email draft — complete with inline banner images and PDF attachments of each article"
4. Show the downloaded `.eml` file
5. Mention: "Opening this in Outlook creates a ready-to-send draft. Just review, add recipients, and send."

> "From 50+ articles to a polished executive briefing in under 5 minutes — with full AI summaries and offline PDFs."

---

## 6. Article Repository Tab (~2 min)

> "Every report we send gets archived here."

1. Click **Repository** in the sidebar
2. Show the archived article cards

**What to show:**
- Each card: title, source, published date, date sent, theme, report week label, LLM score
- **PDF badge**: green if a PDF is archived, grey if not — click to view the PDF
- Filters: by theme, source, section title, report week

**Demo — Edit an article:**
1. Click **"Edit"** on any article card
2. Show the expandable edit panel: title, source, theme, POI, section title, summary, tags, notes
3. Mention: "We can add tags and notes for future reference"

**Point out bulk features:**
- **Export CSV**: download all archived articles as a spreadsheet
- **Bulk PDFs**: generate PDFs for selected articles
- **Delete Selected**: remove articles from the archive

> "This is our institutional memory — every article we've ever briefed on, fully searchable, with metadata and offline copies."

---

## 7. Wrap-Up (~1 min)

> "Let me recap the pipeline:"

1. **RSS Feeds** — 50+ sources monitored daily
2. **Theme Rules** — keyword-based categorisation with exclude filters
3. **Daily Ingest** — automated fetch, parse, deduplicate, and AI scoring
4. **Raw Articles** — the workspace where AI surfaces the most relevant articles
5. **Report Builder** — one-click generation of executive briefings with AI summaries and PDFs
6. **Article Repository** — full archive of everything we've sent

> "The key value: what used to take a team member half a day — scanning dozens of sources, reading articles, writing summaries, formatting emails — now takes about 5 minutes of curation. The AI does the heavy lifting; humans make the final editorial call."

---

## Quick Reference — Key Actions Cheat Sheet

| Action | Where | How |
|--------|-------|-----|
| Add RSS feed | RSS Feeds tab | Paste URL → "Discover & Add" |
| Test a feed | RSS Feeds tab | Click "Test" button on feed row |
| Add/edit theme rule | Theme Rules tab | Edit row → Save Changes |
| Run daily ingest | Raw Articles → Actions | "Daily Search & Prune" |
| Fresh full ingest | Raw Articles → Actions | "Fresh Search" (clears + re-ingests) |
| Rescore all articles | Raw Articles → Actions | "Re-read All Articles" |
| View article detail | Raw Articles | Click card title |
| Filter by theme | Raw Articles → Filters | Add theme chip |
| Show only recommended | Raw Articles → Filters | Toggle "LLM recommended only" |
| Select for report | Raw Articles | Click card checkbox |
| Generate preview | Raw Articles → Report Builder | "Generate preview" |
| Download email draft | Raw Articles → Report Builder | "Download .eml" |
| Archive to repository | Raw Articles → Report Builder | Check "Save to repo" before download |
| Export archived articles | Repository tab | "Export CSV" |
| Manually archive article | Repository tab | "+ Add Article" → paste URL |

---

## Tips for Presenters

- **If the demo environment has no articles:** Run "Fresh Search" from the Actions menu before the demo (takes ~3 min). Or use "Daily Search & Prune" if feeds are already set up.
- **If LLM scoring hasn't run:** Articles will show without scores. Run "Re-read All" from Actions, or click "Refresh" on individual cards.
- **If preview takes too long:** The first preview builds topics from scratch (~60s). Subsequent previews with the same selection use a 10-minute cache and are instant.
- **Best demo articles:** Filter by "LLM recommended only" and sort by score to find the strongest examples.
- **Offline demo:** The app requires internet access (RSS feeds, AI APIs, Google Sheets backend). There is no offline mode.
