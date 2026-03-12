# HorizonScanner — Success Metrics

## Why "Top-Ranked = Success" Doesn't Work

HorizonScanner scores and ranks articles by relevance using LLM. The intuitive success measure — "officers should pick the top-ranked articles" — is misleading.

Officers don't just want the "best" articles overall. They need to **cover specific topics** for the weekly FutureScans report. An officer scrolling past highly-ranked labour market articles to find one on industrial relations isn't rejecting the system — they're doing their job. A high "replacement rate" (picking lower-ranked articles) can mean the system is working *exactly as intended*, because it gave them enough good options across themes to choose from.

**The real question is:** Can officers find enough good articles across the topics they need to cover?

We measure this with two metrics that form an input→output chain.

---

## Metric 1: Per-Theme Depth

> "For each theme, does the article pool have enough good options?"

### What it measures

After each ingestion cycle, count how many articles per active theme received an LLM recommendation of **"publish"** or **"maybe"**. This tells you whether officers have meaningful choices when they filter by a specific theme.

### Where the data lives

| Sheet | Columns used |
|-------|-------------|
| **Raw Articles** | Theme (E), LLM Recommendation (J) |
| **ThemeRules** | Theme (A), Active (D) |

### How to compute

For each active theme in ThemeRules:

```
depth = count of Raw Articles WHERE
  theme = [this theme] AND
  llm_recommendation IN ("publish", "maybe")
```

### What "good" looks like

- **3+ publish/maybe articles per theme per ingest cycle** — officers have real choices
- **1-2 articles** — thin; officers may struggle to find something suitable
- **0 articles** — dead zone; this theme is not being served by current feeds/keywords

### When depth is low for a theme

1. **Check RSS feeds** — are there feeds that cover this theme? Are they active?
2. **Check keywords** — are the ThemeRules keywords for this theme too narrow or outdated?
3. **Check scoring** — is the LLM scoring prompt inadvertently penalising this topic area?
4. **Add feeds** — use Feed Discovery to find new RSS sources covering the underserved theme

---

## Metric 2: Theme Coverage

> "Over time, are all themes actually making it into reports?"

### What it measures

Over a rolling window (e.g., trailing 4 weeks), what percentage of active themes have at least one article in the Article Repository? This measures whether the *output* — the actual sent reports — covers the breadth of topics officers are supposed to scan.

### Where the data lives

| Sheet | Columns used |
|-------|-------------|
| **Article Repository** | Theme (E), Report Week (K), Date Sent (L) |
| **ThemeRules** | Theme (A), Active (D) |

### How to compute

Over a trailing 4-week window:

```
themes_in_reports = distinct values of Theme in Article Repository
                    WHERE report_week falls within the window

active_themes     = distinct themes from ThemeRules WHERE active = true

coverage_rate     = count(themes_in_reports) / count(active_themes)

gaps              = active_themes NOT IN themes_in_reports
```

### What "good" looks like

- **60%+ coverage per month** — most themes are getting regular representation
- **40-60%** — some themes are consistently underserved; investigate
- **Below 40%** — reports are concentrating on a few themes; breadth is suffering

Note: not every theme needs to appear every week. Some themes naturally alternate. The 4-week rolling window accounts for this.

### When coverage is low for a theme

First, check **Per-Theme Depth** for that theme:

- **Depth is also low** → The system isn't surfacing enough good articles for this theme. Follow the depth remediation steps above (add feeds, tune keywords).
- **Depth is fine but coverage is low** → Good articles exist but officers aren't selecting them. This could mean:
  - The theme is no longer a priority (consider deactivating it in ThemeRules)
  - Officers don't notice articles for this theme (check if the UI filtering/sorting makes them hard to find)
  - The LLM summaries for this theme aren't compelling enough to catch officers' attention

---

## How the Metrics Chain Together

```
Per-Theme Depth (input)          Theme Coverage (output)
"Are good articles available     "Are all themes making it
 for each theme?"          →      into sent reports?"
```

**Diagnosis flow:**

1. A theme has low coverage in reports
2. Check its depth in Raw Articles
   - If depth is low → feed/keyword problem → add RSS feeds, tune ThemeRules
   - If depth is fine → selection/priority problem → review with officers or adjust theme list

This keeps measurement simple and actionable — two numbers that tell you whether the system is serving its purpose.
