#!/usr/bin/env python3
"""Generate HorizonScanner / FutureScan demo presentation as PowerPoint."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── Colour palette ──────────────────────────────────────────────────
NAVY      = RGBColor(0x0B, 0x1D, 0x3A)
TEAL      = RGBColor(0x00, 0x96, 0x88)
LIGHT_BG  = RGBColor(0xF5, 0xF7, 0xFA)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
DARK_TEXT  = RGBColor(0x1A, 0x1A, 0x2E)
MID_GREY  = RGBColor(0x66, 0x66, 0x66)
ACCENT_ORANGE = RGBColor(0xFF, 0x8F, 0x00)
ACCENT_BLUE   = RGBColor(0x1E, 0x88, 0xE5)
ACCENT_GREEN  = RGBColor(0x43, 0xA0, 0x47)
ACCENT_RED    = RGBColor(0xE5, 0x3E, 0x3E)

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)


# ── Helpers ─────────────────────────────────────────────────────────
def add_bg(slide, color=NAVY):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_shape(slide, left, top, width, height, fill_color=None, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color or WHITE
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, left, top, width, height):
    return slide.shapes.add_textbox(left, top, width, height)


def set_text(tf, text, size=18, color=DARK_TEXT, bold=False, alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return p


def add_para(tf, text, size=18, color=DARK_TEXT, bold=False, space_before=Pt(6), bullet=False, font_name="Calibri"):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    if space_before:
        p.space_before = space_before
    if bullet:
        p.level = 0
        pPr = p._pPr
        if pPr is None:
            from pptx.oxml.ns import qn
            pPr = p._p.get_or_add_pPr()
        from pptx.oxml.ns import qn
        buChar = pPr.makeelement(qn('a:buChar'), {'char': '\u2022'})
        # Remove existing buNone if any
        for child in list(pPr):
            if child.tag.endswith('buNone'):
                pPr.remove(child)
        pPr.append(buChar)
    return p


def card(slide, left, top, width, height, title, body_lines, accent_color=TEAL):
    """Draw a card with colored top accent bar."""
    # Card body
    shape = add_shape(slide, left, top, width, height, fill_color=WHITE)
    shape.shadow.inherit = False
    # Accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, Pt(4))
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent_color
    bar.line.fill.background()
    # Title
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_top = Pt(16)
    tf.margin_left = Pt(12)
    tf.margin_right = Pt(12)
    set_text(tf, title, size=16, bold=True, color=accent_color)
    for line in body_lines:
        add_para(tf, line, size=13, color=MID_GREY, space_before=Pt(4))
    return shape


def section_header(slide, number, title, subtitle=""):
    """Full-width section header slide."""
    add_bg(slide, NAVY)
    # Number circle
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5.6), Inches(2.2), Inches(1.1), Inches(1.1))
    circle.fill.solid()
    circle.fill.fore_color.rgb = TEAL
    circle.line.fill.background()
    tf = circle.text_frame
    tf.word_wrap = False
    set_text(tf, str(number), size=36, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    # hack to vertically center
    tf.margin_top = Pt(12)

    # Title
    tb = add_textbox(slide, Inches(1), Inches(3.6), Inches(11), Inches(1.2))
    set_text(tb.text_frame, title, size=40, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    # Subtitle
    if subtitle:
        tb2 = add_textbox(slide, Inches(2), Inches(4.9), Inches(9), Inches(0.8))
        set_text(tb2.text_frame, subtitle, size=20, color=RGBColor(0xAA, 0xCC, 0xDD), alignment=PP_ALIGN.CENTER)


def arrow_right(slide, left, top, size=Inches(0.4)):
    arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, left, top, size, Inches(0.3))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = TEAL
    arrow.line.fill.background()
    return arrow


# ══════════════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide, NAVY)

# Decorative line
line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(2.4), Inches(2), Pt(4))
line.fill.solid(); line.fill.fore_color.rgb = TEAL; line.line.fill.background()

tb = add_textbox(slide, Inches(1), Inches(2.6), Inches(11), Inches(1.5))
set_text(tb.text_frame, "HorizonScanner  /  FutureScan", size=44, color=WHITE, bold=True)
add_para(tb.text_frame, "AI-Powered Horizon Scanning for Workforce & Workplace Policy", size=22, color=RGBColor(0x80, 0xCB, 0xC4))

tb2 = add_textbox(slide, Inches(1), Inches(4.8), Inches(6), Inches(1.2))
set_text(tb2.text_frame, "Sharing Session", size=20, color=RGBColor(0x99, 0xAA, 0xBB))
add_para(tb2.text_frame, "Ministry of Manpower, Singapore", size=16, color=RGBColor(0x77, 0x88, 0x99))

# ══════════════════════════════════════════════════════════════════════
# SLIDE 2 — AGENDA
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(5), Inches(0.8))
set_text(tb.text_frame, "Agenda", size=36, color=NAVY, bold=True)

agenda_items = [
    ("1", "The Problem", "Why horizon scanning is hard"),
    ("2", "Our Solution", "What HorizonScanner does"),
    ("3", "How It Works", "Architecture & end-to-end workflow"),
    ("4", "AI Under the Hood", "LLM scoring, filtering & summarisation"),
    ("5", "Live Demo", "Walkthrough of the web app"),
    ("6", "Results & Impact", "What we've achieved so far"),
    ("7", "What's Next", "Roadmap & discussion"),
]

for i, (num, title, desc) in enumerate(agenda_items):
    y = Inches(1.5) + Inches(0.72) * i
    # Number pill
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.2), y, Inches(0.5), Inches(0.5))
    pill.fill.solid(); pill.fill.fore_color.rgb = TEAL; pill.line.fill.background()
    set_text(pill.text_frame, num, size=16, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    pill.text_frame.margin_top = Pt(4)
    # Title
    tb = add_textbox(slide, Inches(2.0), y, Inches(4), Inches(0.35))
    set_text(tb.text_frame, title, size=20, color=NAVY, bold=True)
    # Description
    tb2 = add_textbox(slide, Inches(2.0), y + Inches(0.30), Inches(6), Inches(0.3))
    set_text(tb2.text_frame, desc, size=14, color=MID_GREY)

# ══════════════════════════════════════════════════════════════════════
# SLIDE 3 — SECTION: THE PROBLEM
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 1, "The Problem", "Why manual horizon scanning doesn't scale")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 4 — PROBLEM DETAILS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "The Challenge of Horizon Scanning", size=32, color=NAVY, bold=True)

challenges = [
    ("Volume", "Hundreds of RSS feeds, thousands of articles per week across global sources", ACCENT_ORANGE),
    ("Relevance", "Most articles are noise — only 5-10% are truly relevant to MOM's policy themes", ACCENT_RED),
    ("Time", "Analysts spend hours reading, filtering, and summarising — time better spent on analysis", ACCENT_BLUE),
    ("Consistency", "Different analysts, different judgements — hard to maintain uniform scoring criteria", ACCENT_GREEN),
]

for i, (title, desc, color) in enumerate(challenges):
    x = Inches(0.6) + Inches(3.1) * i
    card(slide, x, Inches(1.8), Inches(2.9), Inches(3.5), title, [desc], accent_color=color)

# Bottom stat bar
stat_bar = add_shape(slide, Inches(0.6), Inches(5.8), Inches(12.1), Inches(1.0), fill_color=NAVY)
tf = stat_bar.text_frame
tf.margin_left = Pt(20)
tf.margin_top = Pt(12)
set_text(tf, "Manual process:  ~4-6 hours/week  |  Coverage gaps  |  Inconsistent quality  |  Limited scalability",
         size=18, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════
# SLIDE 5 — SECTION: OUR SOLUTION
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 2, "Our Solution", "HorizonScanner — automated, AI-augmented horizon scanning")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 6 — SOLUTION OVERVIEW
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "What Is HorizonScanner?", size=32, color=NAVY, bold=True)

tb2 = add_textbox(slide, Inches(0.8), Inches(1.3), Inches(11), Inches(0.8))
set_text(tb2.text_frame,
         "A Google Apps Script system that automatically ingests, filters, scores, and summarises "
         "policy-relevant news from RSS feeds — delivering curated weekly reports to your inbox.",
         size=18, color=MID_GREY)

features = [
    ("Automated RSS Ingestion", ["Fetches from 50+ RSS feeds daily", "Keyword & theme rule matching",
     "Deduplication & pruning", "Google News URL resolution"], TEAL),
    ("AI-Powered Analysis", ["LLM scoring (Gemini / OpenAI)", "Relevance filtering (publish / maybe / skip)",
     "Auto-generated summaries", "Configurable scoring dimensions"], ACCENT_BLUE),
    ("Report Generation", ["One-click weekly reports", "Outlook-ready EML with inline images",
     "PDF article archival", "Article Repository for history"], ACCENT_ORANGE),
    ("Web Dashboard", ["Full web app UI (5 tabs)", "Real-time ingest progress", "Theme & feed management",
     "Bulk operations & search"], ACCENT_GREEN),
]

for i, (title, bullets, color) in enumerate(features):
    x = Inches(0.5) + Inches(3.15) * i
    c = card(slide, x, Inches(2.3), Inches(3.0), Inches(4.5), title, [], accent_color=color)
    tf = c.text_frame
    for b in bullets:
        add_para(tf, b, size=13, color=MID_GREY, space_before=Pt(6), bullet=True)


# ══════════════════════════════════════════════════════════════════════
# SLIDE 7 — KEY BENEFITS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Key Benefits", size=32, color=NAVY, bold=True)

benefits = [
    ("~90% Time Saved", "From 4-6 hours to ~30 minutes of review per week", TEAL),
    ("Broader Coverage", "50+ feeds monitored 24/7 — no articles missed", ACCENT_BLUE),
    ("Consistent Scoring", "AI applies the same criteria every time, with configurable weights", ACCENT_ORANGE),
    ("Zero Infrastructure", "Runs entirely on Google Workspace — no servers, no DevOps", ACCENT_GREEN),
]

for i, (title, desc, color) in enumerate(benefits):
    x = Inches(0.6) + Inches(3.1) * i
    y = Inches(1.6)
    # Icon circle
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.9), y, Inches(1.1), Inches(1.1))
    circle.fill.solid(); circle.fill.fore_color.rgb = color; circle.line.fill.background()
    tf = circle.text_frame
    tf.margin_top = Pt(14)
    # Use a simple icon character
    icons = ["\u23F1", "\U0001F310", "\U0001F3AF", "\u2601"]
    set_text(tf, icons[i], size=32, color=WHITE, alignment=PP_ALIGN.CENTER)
    # Title
    tb = add_textbox(slide, x, y + Inches(1.3), Inches(2.9), Inches(0.5))
    set_text(tb.text_frame, title, size=20, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    # Desc
    tb2 = add_textbox(slide, x, y + Inches(1.8), Inches(2.9), Inches(0.8))
    set_text(tb2.text_frame, desc, size=14, color=MID_GREY, alignment=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════
# SLIDE 8 — SECTION: HOW IT WORKS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 3, "How It Works", "Architecture & end-to-end workflow")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 9 — ARCHITECTURE OVERVIEW
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "System Architecture", size=32, color=NAVY, bold=True)

# Architecture flow boxes
flow_items = [
    ("RSS Feeds\n(50+ sources)", ACCENT_BLUE),
    ("Ingest Pipeline\n(IngestService.gs)", TEAL),
    ("Theme Rules\nFiltering", ACCENT_ORANGE),
    ("AI Scoring\n(Gemini / OpenAI)", ACCENT_GREEN),
    ("Raw Articles\nSheet", ACCENT_BLUE),
    ("Report Builder\n(Email / PDF)", NAVY),
]

box_w = Inches(1.7)
box_h = Inches(1.2)
start_x = Inches(0.6)
y = Inches(2.0)
gap = Inches(0.35)

for i, (label, color) in enumerate(flow_items):
    x = start_x + (box_w + gap) * i
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, box_w, box_h)
    shape.fill.solid(); shape.fill.fore_color.rgb = color; shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_top = Pt(8)
    tf.margin_left = Pt(6); tf.margin_right = Pt(6)
    set_text(tf, label, size=13, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    # Arrow between boxes
    if i < len(flow_items) - 1:
        arrow_right(slide, x + box_w + Pt(4), y + Inches(0.45), size=Inches(0.25))

# Bottom layer — data stores
stores = [
    ("Google Sheets\n(Database)", Inches(1.5)),
    ("Google Drive\n(PDF Archive)", Inches(5.0)),
    ("CacheService\n(Progress)", Inches(8.5)),
]

for label, sx in stores:
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, sx, Inches(4.0), Inches(2.5), Inches(0.9))
    shape.fill.solid(); shape.fill.fore_color.rgb = RGBColor(0xE8, 0xEA, 0xED); shape.line.color.rgb = MID_GREY; shape.line.width = Pt(1)
    tf = shape.text_frame; tf.word_wrap = True; tf.margin_top = Pt(6)
    set_text(tf, label, size=13, color=MID_GREY, bold=True, alignment=PP_ALIGN.CENTER)

# Label
tb3 = add_textbox(slide, Inches(0.8), Inches(3.5), Inches(3), Inches(0.4))
set_text(tb3.text_frame, "Data Layer:", size=14, color=NAVY, bold=True)

# Tech stack note
tb4 = add_textbox(slide, Inches(0.8), Inches(5.4), Inches(11), Inches(1.5))
set_text(tb4.text_frame, "Tech Stack", size=20, color=NAVY, bold=True)
for item in ["Google Apps Script (V8 runtime) — no servers, no deployment pipeline",
             "Google Sheets as database — familiar, auditable, easy to inspect",
             "Gemini / OpenAI APIs — provider-agnostic AI layer with batch processing",
             "Web App (HtmlService) — full-featured UI accessible via URL"]:
    add_para(tb4.text_frame, item, size=14, color=MID_GREY, bullet=True, space_before=Pt(4))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 10 — INGEST PIPELINE
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "The Ingest Pipeline", size=32, color=NAVY, bold=True)

tb2 = add_textbox(slide, Inches(0.8), Inches(1.2), Inches(11), Inches(0.6))
set_text(tb2.text_frame, "From RSS feeds to scored, summarised articles in one automated run", size=18, color=MID_GREY)

steps = [
    ("1. Fetch Feeds", "Parallel fetch of all active RSS feeds\n(batch of 15, timeout 15s)", ACCENT_BLUE),
    ("2. Parse XML", "Extract entries from RSS 2.0\nand Atom feeds", TEAL),
    ("3. Theme Matching", "Match against keyword rules\nper theme & point of interest", ACCENT_ORANGE),
    ("4. Deduplication", "URL normalisation +\ntitle dedup to avoid repeats", ACCENT_RED),
    ("5. Enrichment", "Fetch article text for\nborderline matches", ACCENT_GREEN),
    ("6. LLM Pre-filter", "AI removes clearly\nirrelevant articles", NAVY),
    ("7. Write to Sheet", "Append surviving articles\nto Raw Articles sheet", ACCENT_BLUE),
]

for i, (title, desc, color) in enumerate(steps):
    x = Inches(0.3) + Inches(1.85) * i
    y = Inches(2.0)
    # Step box
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.7), Inches(2.2))
    shape.fill.solid(); shape.fill.fore_color.rgb = WHITE
    shape.line.color.rgb = color; shape.line.width = Pt(2)
    tf = shape.text_frame; tf.word_wrap = True
    tf.margin_top = Pt(8); tf.margin_left = Pt(6); tf.margin_right = Pt(6)
    set_text(tf, title, size=14, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    add_para(tf, desc, size=11, color=MID_GREY, space_before=Pt(8))
    tf.paragraphs[-1].alignment = PP_ALIGN.CENTER
    # Arrow
    if i < len(steps) - 1:
        arrow_right(slide, x + Inches(1.72), y + Inches(1.0), size=Inches(0.12))

# Time budget note
note = add_shape(slide, Inches(0.8), Inches(4.8), Inches(11.7), Inches(1.0), fill_color=RGBColor(0xE3, 0xF2, 0xFD))
note.line.fill.background()
tf = note.text_frame; tf.margin_left = Pt(16); tf.margin_top = Pt(10)
set_text(tf, "Time Budget Aware", size=16, color=ACCENT_BLUE, bold=True)
add_para(tf, "GAS has a 6-minute execution limit. The pipeline uses a time budget pattern (t0 + maxRuntimeMs) "
         "to gracefully stop before hitting the limit. Unfinished work is picked up in the next scheduled run.",
         size=13, color=MID_GREY, space_before=Pt(4))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 11 — SECTION: AI UNDER THE HOOD
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 4, "AI Under the Hood", "LLM scoring, filtering & summarisation")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 12 — AI SCORING
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "AI-Powered Article Scoring", size=32, color=NAVY, bold=True)

# Left side — scoring dimensions
left_card = card(slide, Inches(0.6), Inches(1.5), Inches(5.8), Inches(5.2),
                 "12 Scoring Dimensions", [], accent_color=TEAL)
tf = left_card.text_frame

dimensions = [
    "Policy relevance — direct policy implications",
    "Programme impact — workforce programme connections",
    "Leadership signals — ministerial/C-suite actions",
    "Labour market — employment & wage trends",
    "Skills & training — workforce development",
    "Industrial relations — unions, disputes, dialogue",
    "Evidence quality — data-backed, research-based",
    "Institutional actions — regulatory/org changes",
    "Emerging trends — novel patterns & disruptions",
    "Foresight value — long-term strategic signals",
    "AI context — AI/automation workforce impact",
    "Keyword density — theme keyword coverage",
]
for d in dimensions:
    add_para(tf, d, size=12, color=MID_GREY, bullet=True, space_before=Pt(3))

# Right side — scoring process
right_card = card(slide, Inches(6.8), Inches(1.5), Inches(5.8), Inches(5.2),
                  "How Scoring Works", [], accent_color=ACCENT_BLUE)
tf = right_card.text_frame

process_items = [
    "1. Article text extracted (up to 6,000 chars)",
    "2. Combined with theme context & user prompt",
    "3. Sent to LLM (Gemini or OpenAI) for structured JSON response",
    "4. LLM returns: score (0-100), recommendation, summary, reasons",
    "5. Gate checks applied (e.g., must be policy-relevant)",
    "6. Results written back to Raw Articles sheet",
    "",
    "Batch processing: 5 parallel requests via fetchAll()",
    "Configurable weights per dimension via ScoringConfig sheet",
    "Score-only mode available for faster bulk processing",
]
for item in process_items:
    if item:
        add_para(tf, item, size=13, color=MID_GREY, space_before=Pt(4))
    else:
        add_para(tf, "", size=6, color=MID_GREY, space_before=Pt(2))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 13 — AI PROVIDERS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Provider-Agnostic AI Layer", size=32, color=NAVY, bold=True)

tb2 = add_textbox(slide, Inches(0.8), Inches(1.2), Inches(11), Inches(0.6))
set_text(tb2.text_frame, "Switch between AI providers without changing any pipeline code", size=18, color=MID_GREY)

# Gemini card
gemini_card = card(slide, Inches(0.8), Inches(2.2), Inches(5.5), Inches(4.0),
                   "Google Gemini", [], accent_color=ACCENT_BLUE)
tf = gemini_card.text_frame
for item in ["Default provider (gemini-2.0-flash)",
             "Structured JSON output via responseSchema",
             "Batch via UrlFetchApp.fetchAll()",
             "Cost-effective for high-volume scoring",
             "Native Google ecosystem integration"]:
    add_para(tf, item, size=14, color=MID_GREY, bullet=True, space_before=Pt(6))

# OpenAI card
openai_card = card(slide, Inches(7.0), Inches(2.2), Inches(5.5), Inches(4.0),
                   "OpenAI (GPT-4o-mini)", [], accent_color=ACCENT_GREEN)
tf = openai_card.text_frame
for item in ["Alternative provider (gpt-4o-mini)",
             "JSON schema response format",
             "Batch via UrlFetchApp.fetchAll()",
             "Higher quality for nuanced scoring",
             "Switch via Script Properties (one setting)"]:
    add_para(tf, item, size=14, color=MID_GREY, bullet=True, space_before=Pt(6))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 14 — SECTION: LIVE DEMO
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 5, "Live Demo", "Walkthrough of the HorizonScanner web app")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 15 — WEB APP TABS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Web App — 5 Tabs", size=32, color=NAVY, bold=True)

tabs = [
    ("Raw Articles", "Browse, search, filter ingested articles. Run LLM scoring. "
     "Generate reports. View AI analysis per article.", TEAL,
     ["Search & faceted filtering", "LLM batch scoring with progress", "One-click report generation",
      "Article-level AI analysis", "Carry-over flagging"]),
    ("RSS Feeds", "Manage RSS feed sources. Test feeds. Auto-discover from URLs. "
     "Bulk add with AI assistance.", ACCENT_BLUE,
     ["Add/edit/delete feeds", "Test feed connectivity", "AI-powered feed discovery", "Bulk import"]),
    ("Theme Rules", "Define themes, points of interest, and keyword matching rules "
     "that drive the ingest filter.", ACCENT_ORANGE,
     ["Theme + POI taxonomy", "Include/exclude keywords", "Active/inactive toggle", "Distribution view"]),
    ("Article Repository", "Archive of all articles included in sent reports. "
     "Searchable history with tags and notes.", ACCENT_GREEN,
     ["Full report history", "Tags & notes editing", "PDF archive links", "Bulk delete"]),
    ("Settings", "Configure AI provider (Gemini/OpenAI), model, and view prompt debug info.",
     NAVY, ["Provider selection", "Model override", "Prompt debugging"]),
]

for i, (name, desc, color, features) in enumerate(tabs):
    y = Inches(1.4) + Inches(1.15) * i
    # Tab name pill
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), y, Inches(2.2), Inches(0.45))
    pill.fill.solid(); pill.fill.fore_color.rgb = color; pill.line.fill.background()
    tf = pill.text_frame; tf.margin_top = Pt(4)
    set_text(tf, name, size=14, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    # Description
    tb = add_textbox(slide, Inches(3.2), y, Inches(4.5), Inches(1.0))
    set_text(tb.text_frame, desc, size=12, color=MID_GREY)
    # Features
    tb2 = add_textbox(slide, Inches(8.0), y - Inches(0.05), Inches(4.5), Inches(1.1))
    for j, f in enumerate(features):
        if j == 0:
            set_text(tb2.text_frame, f, size=12, color=DARK_TEXT, bold=False)
        else:
            add_para(tb2.text_frame, f, size=12, color=DARK_TEXT, space_before=Pt(2))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 16 — DEMO: RAW ARTICLES WORKFLOW
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Demo: Raw Articles Workflow", size=32, color=NAVY, bold=True)

demo_steps = [
    ("Ingest", "Click 'Import RSS'\nto fetch articles\nfrom all active feeds", ACCENT_BLUE),
    ("Filter & Search", "Use facets (theme,\nsource, score) to\nnarrow results", TEAL),
    ("LLM Score", "Run batch AI scoring\nto rank articles by\npolicy relevance", ACCENT_ORANGE),
    ("Review", "Read AI summaries\nand recommendations\nfor each article", ACCENT_GREEN),
    ("Report", "Select top articles\nand generate weekly\nFutureScan report", NAVY),
]

for i, (title, desc, color) in enumerate(demo_steps):
    x = Inches(0.4) + Inches(2.55) * i
    y = Inches(1.6)
    # Step number
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.75), y, Inches(0.6), Inches(0.6))
    circle.fill.solid(); circle.fill.fore_color.rgb = color; circle.line.fill.background()
    tf = circle.text_frame; tf.margin_top = Pt(6)
    set_text(tf, str(i + 1), size=20, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    # Card
    shape = add_shape(slide, x, y + Inches(0.8), Inches(2.3), Inches(2.0), fill_color=WHITE)
    shape.line.color.rgb = color; shape.line.width = Pt(2)
    tf = shape.text_frame; tf.word_wrap = True; tf.margin_top = Pt(10); tf.margin_left = Pt(10)
    set_text(tf, title, size=16, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    add_para(tf, desc, size=12, color=MID_GREY, space_before=Pt(8))
    tf.paragraphs[-1].alignment = PP_ALIGN.CENTER
    # Arrow
    if i < len(demo_steps) - 1:
        arrow_right(slide, x + Inches(2.35), y + Inches(1.7), size=Inches(0.18))

# Placeholder for screenshot
placeholder = add_shape(slide, Inches(0.8), Inches(4.8), Inches(11.7), Inches(2.2),
                        fill_color=RGBColor(0xE8, 0xEA, 0xED), line_color=MID_GREY)
tf = placeholder.text_frame; tf.margin_top = Pt(30)
set_text(tf, "[Insert screenshot of Raw Articles tab here]",
         size=18, color=MID_GREY, alignment=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════
# SLIDE 17 — DEMO: REPORT GENERATION
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Demo: Report Generation", size=32, color=NAVY, bold=True)

# Left - process
left = card(slide, Inches(0.6), Inches(1.5), Inches(5.5), Inches(5.2),
            "Report Pipeline", [], accent_color=TEAL)
tf = left.text_frame
steps = [
    "1. Select approved articles (or use LLM recommendations)",
    "2. System fetches full article text & metadata",
    "3. AI generates: section title, 200-word summary, relevance assessment",
    "4. Google News URLs automatically resolved to publisher URLs",
    "5. PDF version generated for each article (replica or reader mode)",
    "6. Email assembled with inline images & banner",
    "7. Output: HTML preview + Outlook-ready .eml file",
    "8. Articles archived to Article Repository with metadata",
]
for s in steps:
    add_para(tf, s, size=13, color=MID_GREY, space_before=Pt(5))

# Right - output formats
right = card(slide, Inches(6.5), Inches(1.5), Inches(6.0), Inches(5.2),
             "Output Formats", [], accent_color=ACCENT_ORANGE)
tf = right.text_frame
formats = [
    ("HTML Preview", "Browser-rendered preview for review before sending"),
    ("Outlook EML (v2)", "Word/Outlook-compatible email with CID inline images"),
    ("EML + PDFs (v3)", "Full package with PDF article attachments"),
    ("Article PDFs", "Standalone PDF of each article (replica or reader mode)"),
    ("Article Repository", "Permanent archive with tags, notes, and PDF links"),
]
for title, desc in formats:
    add_para(tf, title, size=14, color=NAVY, bold=True, space_before=Pt(10))
    add_para(tf, desc, size=12, color=MID_GREY, space_before=Pt(2))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 18 — SECTION: RESULTS & IMPACT
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 6, "Results & Impact", "What we've achieved so far")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 19 — IMPACT METRICS
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Impact & Results", size=32, color=NAVY, bold=True)

tb2 = add_textbox(slide, Inches(0.8), Inches(1.2), Inches(11), Inches(0.5))
set_text(tb2.text_frame, "[Update these metrics with your actual numbers]", size=16, color=ACCENT_RED, bold=True)

metrics = [
    ("Hours Saved\nPer Week", "X hrs", TEAL),
    ("Articles\nProcessed", "X,XXX", ACCENT_BLUE),
    ("RSS Feeds\nMonitored", "XX+", ACCENT_ORANGE),
    ("Reports\nGenerated", "XX", ACCENT_GREEN),
]

for i, (label, value, color) in enumerate(metrics):
    x = Inches(0.6) + Inches(3.1) * i
    y = Inches(2.0)
    shape = add_shape(slide, x, y, Inches(2.9), Inches(2.5), fill_color=WHITE)
    shape.line.color.rgb = color; shape.line.width = Pt(2)
    tf = shape.text_frame; tf.word_wrap = True; tf.margin_top = Pt(16)
    set_text(tf, value, size=48, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    add_para(tf, label, size=16, color=MID_GREY, space_before=Pt(12))
    tf.paragraphs[-1].alignment = PP_ALIGN.CENTER

# Qualitative benefits
tb3 = add_textbox(slide, Inches(0.8), Inches(5.0), Inches(11.5), Inches(2.0))
set_text(tb3.text_frame, "Qualitative Benefits", size=20, color=NAVY, bold=True)
for item in [
    "Analysts focus on analysis, not data gathering — higher-value work",
    "Broader international coverage catches signals that manual scanning misses",
    "Consistent AI-scored pipeline ensures no important article falls through cracks",
    "Institutional knowledge preserved in Article Repository with full history",
]:
    add_para(tb3.text_frame, item, size=14, color=MID_GREY, bullet=True, space_before=Pt(4))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 20 — SECTION: WHAT'S NEXT
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
section_header(slide, 7, "What's Next", "Roadmap & future directions")

# ══════════════════════════════════════════════════════════════════════
# SLIDE 21 — ROADMAP
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, LIGHT_BG)

tb = add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.8))
set_text(tb.text_frame, "Roadmap & Future Directions", size=32, color=NAVY, bold=True)

tb2 = add_textbox(slide, Inches(0.8), Inches(1.2), Inches(11), Inches(0.5))
set_text(tb2.text_frame, "[Customise these items to reflect your actual priorities]", size=16, color=ACCENT_RED, bold=True)

roadmap = [
    ("Near Term", [
        "Fine-tune scoring weights based on analyst feedback",
        "Expand RSS feed coverage to new regions/topics",
        "Add carry-over tracking for multi-week stories",
    ], TEAL),
    ("Medium Term", [
        "Trend detection across weeks (emerging vs fading topics)",
        "Executive summary generation for leadership briefings",
        "Integration with internal knowledge management systems",
    ], ACCENT_BLUE),
    ("Long Term", [
        "Multi-language support for non-English sources",
        "Predictive horizon scanning using historical patterns",
        "Cross-ministry sharing and collaboration features",
    ], ACCENT_ORANGE),
]

for i, (phase, items, color) in enumerate(roadmap):
    x = Inches(0.6) + Inches(4.1) * i
    c = card(slide, x, Inches(2.0), Inches(3.9), Inches(4.5), phase, [], accent_color=color)
    tf = c.text_frame
    for item in items:
        add_para(tf, item, size=14, color=MID_GREY, bullet=True, space_before=Pt(8))


# ══════════════════════════════════════════════════════════════════════
# SLIDE 22 — Q&A / THANK YOU
# ══════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)

line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.2), Inches(2.8), Inches(3), Pt(4))
line.fill.solid(); line.fill.fore_color.rgb = TEAL; line.line.fill.background()

tb = add_textbox(slide, Inches(1), Inches(3.0), Inches(11), Inches(1.2))
set_text(tb.text_frame, "Thank You", size=48, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

tb2 = add_textbox(slide, Inches(2), Inches(4.2), Inches(9), Inches(0.8))
set_text(tb2.text_frame, "Questions & Discussion", size=24, color=RGBColor(0x80, 0xCB, 0xC4), alignment=PP_ALIGN.CENTER)

tb3 = add_textbox(slide, Inches(3), Inches(5.5), Inches(7), Inches(0.5))
set_text(tb3.text_frame, "HorizonScanner  |  Ministry of Manpower, Singapore", size=16, color=RGBColor(0x77, 0x88, 0x99), alignment=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════════
output_path = "/home/user/HorizonScanner/HorizonScanner_Demo_Slides.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
