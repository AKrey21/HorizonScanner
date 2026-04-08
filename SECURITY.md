# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in HorizonScanner, please report it responsibly.

**How to report:**

1. **Preferred**: Open a [private security advisory](https://github.com/akrey21/HorizonScanner/security/advisories/new) on this repository.
2. **Alternative**: Email the repository owner directly (see GitHub profile).

**Please do not** open a public issue for security vulnerabilities.

**What to include:**

- Description of the vulnerability
- Steps to reproduce
- Potential impact
- Suggested fix (if any)

**Response timeline:**

- Acknowledgement within **5 business days**
- Triage and initial assessment within **10 business days**
- We will coordinate with you on disclosure timing once a fix is available

---

## Scope

### In scope

- Google Apps Script source code in this repository (all `.gs` and `.html` files)
- Web app access control and authorization logic
- API key handling and storage
- Input validation and output sanitization
- Data flow to external services (AI providers, scraping APIs, image proxies)

### Out of scope

- Google infrastructure (Apps Script runtime, Google Drive, Google Sheets, Google OAuth)
- Third-party API providers (Google Gemini, OpenAI, ScraperAPI, ScrapingAnt, ScrapingBee, weserv.nl, Archive.org)
- Browser-side vulnerabilities in Google's Apps Script HTML service sandbox

For vulnerabilities in Google's infrastructure, report to [Google's Vulnerability Reward Program](https://bughunters.google.com/).

---

## Security Architecture

### Authentication and access control

HorizonScanner is a Google Apps Script web app. It does **not** implement its own authentication layer — it relies entirely on Google's deployment access controls.

Key configuration in `appsscript.json`:

| Setting | Value | Meaning |
|---------|-------|---------|
| `executeAs` | `USER_DEPLOYING` | The app runs with the deployer's Google account permissions |
| `access` | Configured at deploy time | Controls who can access the web app URL |

Deployers should choose the appropriate access level for their environment (see [Deployer Guidance](#security-guidance-for-deployers) below).

### API key storage

API keys for AI providers and scraping services are stored in **Google Apps Script Script Properties** — a server-side key-value store managed by Google. These values are:

- Accessible only to users with **editor access** to the Apps Script project
- Never exposed to the client-side (HTML/JavaScript served to browsers)
- Transmitted to external APIs via HTTPS request headers

Keys stored: `GEMINI_API_KEY`, `OPENAI_API_KEY`, `SCRAPE_KEY`

### OAuth scopes

The app requests three OAuth scopes, each required for core functionality:

| Scope | Why it's needed |
|-------|-----------------|
| `script.external_request` | Fetch RSS feeds, call AI APIs, fetch article content, proxy images |
| `drive` | Store generated PDF reports in Google Drive archive folders |
| `spreadsheets` | Read/write the Google Sheets database (articles, feeds, theme rules, config) |

### Data classification

HorizonScanner processes **publicly available news articles**. The data flowing through the system includes:

- News article metadata (titles, URLs, publication dates, sources) — all public
- AI-generated summaries and relevance scores — derived from public content
- User configuration (RSS feeds, theme rules, keywords) — operational, not sensitive
- Generated reports (HTML emails, PDFs) — compiled from public content

The system does **not** handle PII, authentication credentials of end users, classified information, or private communications. The app does not send emails directly — it generates `.eml` files for manual review and sending.

---

## Security Guidance for Deployers

### Restrict script editor access

Anyone with **editor access** to the Apps Script project can view Script Properties, including API keys. Limit editor access to authorized personnel only. Use Google Workspace sharing controls to manage this.

### Choose the right web app access level

When deploying the web app, select the access level appropriate for your organization:

| Access setting | Who can access | Recommended for |
|----------------|---------------|-----------------|
| **Only myself** | Only the deployer | Testing and development |
| **Anyone within [domain]** | Users in your Google Workspace domain | Internal organizational use |
| **Anyone** | Anyone with the URL (Google sign-in required) | Broader access with authentication |
| **Anyone, including anonymous** | No authentication required | **Not recommended** — allows unauthenticated access |

### Rotate API keys

Periodically rotate your AI provider and scraping service API keys. Update them in **Apps Script > Project Settings > Script Properties**.

### Secure the Drive archive folder

If you use PDF archival (`REPO_FOLDER_ID`), ensure the Google Drive folder has appropriate sharing restrictions. The app creates files using the deployer's Drive permissions.

### Monitor execution logs

Review Apps Script execution logs periodically for unusual activity. Logs are available at **Apps Script > Executions** and via Google Cloud Logging (Stackdriver) if enabled.

---

## External Dependencies

The app makes outbound HTTPS requests to these services:

| Service | Data sent | Purpose |
|---------|-----------|---------|
| Google Gemini API | Article text (up to 6,000 chars), scoring prompts | AI-powered article scoring and summarization |
| OpenAI API | Article text (up to 6,000 chars), scoring prompts | Alternative AI provider for scoring |
| ScraperAPI / ScrapingAnt / ScrapingBee | Article URLs | Full-text article fetching (bypasses paywalls/bot blocks) |
| weserv.nl | Image URLs | Image proxy for email/report inline images |
| Archive.org Wayback Machine | Article URLs | Fallback article fetching via cached versions |
| RSS/Atom feed endpoints | HTTP GET requests | News feed ingestion (user-configured feed URLs) |
| Article publisher websites | HTTP GET requests | Article metadata and content extraction |

All outbound requests use HTTPS via Google's `UrlFetchApp` service.

---

## Input Handling

HorizonScanner ingests content from untrusted external sources (RSS feeds, news websites). The following sanitization measures are applied:

| Function | Purpose | Location |
|----------|---------|----------|
| `escapeHtml_()` | Escapes `&`, `<`, `>`, `"`, `'` in output HTML | `Config.gs` |
| `sanitizeHtmlBasic_()` | Strips `<script>`, `<iframe>` tags and `on*` event handlers | `Email.gs` |
| `sanitizeHttpUrl_()` | Validates and normalizes URLs, enforces HTTPS | `Config.gs` |
| `isCorruptedUrlString_()` | Detects malformed URLs containing newlines, script tags, or multiple URLs | `Config.gs` |
| `normalizeLink_()` | Strips tracking parameters (UTM, fbclid, gclid) from URLs | `Config.gs` |
| `pdf_stripHeavyTags_()` | Removes `<script>`, `<style>`, `<iframe>` from HTML before PDF rendering | `pdf.gs` |

RSS/Atom XML is parsed using Google's built-in `XmlService`, which provides standard XML parsing protections.
