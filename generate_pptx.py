from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ─── Design System ────────────────────────────────────────────────────────────
NAVY       = RGBColor(0x1A, 0x2B, 0x4A)
TEAL       = RGBColor(0x00, 0xC4, 0xB4)
AMBER      = RGBColor(0xF5, 0xA6, 0x23)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
OFF_WHITE  = RGBColor(0xF8, 0xF8, 0xF8)
ICE_BLUE   = RGBColor(0xB8, 0xD4, 0xE8)
DEEP_BLUE  = RGBColor(0x0A, 0x16, 0x28)
LIGHT_GRAY = RGBColor(0xDD, 0xE4, 0xED)
MID_GRAY   = RGBColor(0x88, 0x99, 0xAA)

W = Inches(13.33)   # widescreen 16:9
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

BLANK = prs.slide_layouts[6]   # truly blank layout


# ─── Helper utilities ─────────────────────────────────────────────────────────

def bg(slide, color):
    """Fill slide background with solid color."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def box(slide, left, top, width, height,
        text="", font_size=18, bold=False, color=WHITE,
        bg_color=None, align=PP_ALIGN.LEFT,
        italic=False, wrap=True, font_name="Calibri"):
    """Add a text box and return the shape."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font_name
    if bg_color:
        txBox.fill.solid()
        txBox.fill.fore_color.rgb = bg_color
    return txBox


def rect(slide, left, top, width, height, fill_color, line_color=None):
    """Add a filled rectangle."""
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_speaker_notes(slide, text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def slide_number(slide, num, total=16):
    box(slide, W - Inches(1.2), H - Inches(0.4), Inches(1.1), Inches(0.3),
        f"{num} / {total}", font_size=11, color=MID_GRAY, align=PP_ALIGN.RIGHT)


def teal_rule(slide, top=Inches(1.05)):
    """Thin teal horizontal rule under the title."""
    rect(slide, Inches(0.5), top, W - Inches(1.0), Pt(3), TEAL)


def section_header(slide, label):
    """Small TEAL pill label above main title."""
    box(slide, Inches(0.5), Inches(0.45), Inches(4), Inches(0.35),
        label.upper(), font_size=11, bold=True, color=TEAL)


def title_line(slide, text, top=Inches(0.65), size=32, color=WHITE):
    box(slide, Inches(0.5), top, W - Inches(1.0), Inches(0.65),
        text, font_size=size, bold=True, color=color)


def multiline_box(slide, left, top, width, height,
                  lines,            # list of (text, size, bold, color, align)
                  bg_color=None, line_spacing=1.0):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    if bg_color:
        txBox.fill.solid()
        txBox.fill.fore_color.rgb = bg_color

    first = True
    for (text, size, bold, color, align) in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txBox


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title Slide
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)

# left dark panel
rect(s, 0, 0, W * 0.55, H, NAVY)
# right accent strip
rect(s, W * 0.55, 0, W * 0.45, H, DEEP_BLUE)
# teal bottom bar
rect(s, 0, H - Inches(0.55), W, Inches(0.55), TEAL)

# Main title
multiline_box(s, Inches(0.5), Inches(1.6), W * 0.52, Inches(1.8), [
    ("Digital Product Passport", 38, True, WHITE, PP_ALIGN.LEFT),
    ("for Product Managers", 38, True, WHITE, PP_ALIGN.LEFT),
], )
box(s, Inches(0.5), Inches(3.5), W * 0.52, Inches(0.5),
    "Turning Compliance into Customer Value",
    font_size=20, bold=False, color=TEAL, italic=True)

# Wow stat box
rect(s, Inches(0.5), Inches(4.3), W * 0.52, Inches(1.6), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.65), Inches(4.45), W * 0.48, Inches(1.35),
    "\"By 2030, every product sold in the EU will carry a DPP.\n"
    "That's 62.5 billion passports — just in textiles alone.\"",
    font_size=14, italic=True, color=ICE_BLUE)

# Right panel labels
box(s, W * 0.57, Inches(1.4), W * 0.4, Inches(0.4),
    "CONSUMER EXPERIENCE", font_size=11, bold=True, color=TEAL)
box(s, W * 0.57, Inches(1.85), W * 0.4, Inches(1.5),
    "📱  QR Scan → Brand Story\n🌿  Sustainability Score\n♻️   Recycling Instructions\n🎯  Loyalty Rewards",
    font_size=14, color=OFF_WHITE)

box(s, W * 0.57, Inches(3.5), W * 0.4, Inches(0.4),
    "INDUSTRIAL REALITY", font_size=11, bold=True, color=AMBER)
box(s, W * 0.57, Inches(3.95), W * 0.4, Inches(1.8),
    "🏭  Factory printing at 600 units/min\n🔗  5 data layers below the surface\n⚖️   Legal constraints in 27 markets\n💰  CAPEX vs OPEX decisions",
    font_size=14, color=OFF_WHITE)

# Bottom bar text
box(s, Inches(0.5), H - Inches(0.48), Inches(6), Inches(0.38),
    "Gal Marom  |  L'Oréal  |  Berlin DPP Conference 2026",
    font_size=12, color=NAVY, bold=True)

add_speaker_notes(s, "Welcome everyone. Today I want to share my journey with the Digital Product Passport at L'Oréal — from fast-testing pilots we called our 'Placebo' tests, all the way to industrial-scale implementations like the EcoBeautyScore. I want to show you how we approach this not just as a legal mandate, but as a massive product opportunity.")
slide_number(s, 1)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — The 2030 Countdown
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Context")
title_line(s, "The Clock Is Running", size=34)

# Timeline bar
bar_top = Inches(1.5)
bar_h = Inches(0.18)
rect(s, Inches(0.5), bar_top, W - Inches(1.0), bar_h, MID_GRAY)
rect(s, Inches(0.5), bar_top, (W - Inches(1.0)) * 0.25, bar_h, TEAL)  # progress to ~2026

milestones = [
    (0.0,  "2024\nNow"),
    (0.25, "2025–26\nBatteries &\nTextiles"),
    (0.55, "2027–28\nConsumer\nGoods"),
    (1.0,  "2030\nESPR Full\nCoverage"),
]
for (pct, label) in milestones:
    x = Inches(0.5) + (W - Inches(1.0)) * pct
    dot_color = TEAL if pct <= 0.25 else AMBER
    rect(s, x - Inches(0.08), bar_top - Inches(0.08), Inches(0.16), Inches(0.34), dot_color)
    box(s, x - Inches(0.7), bar_top + Inches(0.28), Inches(1.4), Inches(0.7),
        label, font_size=11, color=OFF_WHITE, align=PP_ALIGN.CENTER)

# Big quote
rect(s, Inches(0.5), Inches(2.7), W - Inches(1.0), Inches(1.05), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.8), Inches(2.82), W - Inches(1.6), Inches(0.82),
    "\"2030 is not a future problem. From an industrial standpoint, 2030 is tomorrow.\"",
    font_size=20, bold=True, color=WHITE, italic=True, align=PP_ALIGN.CENTER)

# Stats row
stats = [
    ("~ALL", "EU product categories\nunder ESPR by 2030\n(food, feed, pharma excluded)"),
    ("46%",  "of brands have\nno DPP plan today\n(Industry Survey, 2026, n=201)"),
    ("$1.59B", "forecast tech spend\non textile DPP alone\nby 2030"),
]
for i, (num, label) in enumerate(stats):
    x = Inches(0.5) + i * Inches(4.2)
    rect(s, x, Inches(4.0), Inches(3.9), Inches(2.6), RGBColor(0x0D, 0x1E, 0x35))
    box(s, x + Inches(0.15), Inches(4.15), Inches(3.6), Inches(0.8),
        num, font_size=40, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.15), Inches(4.95), Inches(3.6), Inches(1.5),
        label, font_size=13, color=OFF_WHITE, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "The EU is introducing the DPP to drive sustainability and transparency. The regulatory framework is still evolving — it's a moving target. But from an industrial standpoint, 2030 is tomorrow. Waiting is the most expensive strategy in the room.")
slide_number(s, 2)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — PM Framework (Feasibility / Viability / Desirability)
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Framework")
title_line(s, "How Product Managers See DPP", size=32)

# Three circles (simulated with rounded rect shapes)
circles = [
    (Inches(1.0),  Inches(2.0), TEAL,             "FEASIBILITY",   "Can we build it?\nAt what cost?"),
    (Inches(5.2),  Inches(2.0), AMBER,             "VIABILITY",     "Does it create\nvalue? For whom?"),
    (Inches(9.4),  Inches(2.0), RGBColor(0x7B,0x68,0xEE), "DESIRABILITY", "Do consumers\nwant it?"),
]
for (cx, cy, clr, lbl, sub) in circles:
    cw = Inches(3.5)
    ch = Inches(3.5)
    c = slide = s.shapes.add_shape(9, cx, cy, cw, ch)   # 9 = oval
    c.fill.solid(); c.fill.fore_color.rgb = clr
    c.fill.fore_color.theme_color  # just access to avoid warning
    c.line.fill.background()
    # make semi-transparent by using a lighter fill manually
    c.fill.fore_color.rgb = clr
    box(s, cx + Inches(0.15), cy + Inches(0.7), cw - Inches(0.3), Inches(0.6),
        lbl, font_size=18, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    box(s, cx + Inches(0.1), cy + Inches(1.35), cw - Inches(0.2), Inches(1.2),
        sub, font_size=13, color=NAVY, align=PP_ALIGN.CENTER)

# Center intersection label
box(s, Inches(5.4), Inches(3.1), Inches(2.5), Inches(0.6),
    "The DPP", font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
    bg_color=NAVY)

# Outer ring label
box(s, Inches(0.3), Inches(5.8), W - Inches(0.6), Inches(0.4),
    "─────────────────── All surrounded by: REGULATION ───────────────────",
    font_size=13, color=MID_GRAY, align=PP_ALIGN.CENTER, italic=True)

# Callout
rect(s, Inches(2.0), Inches(6.35), W - Inches(4.0), Inches(0.75), DEEP_BLUE)
box(s, Inches(2.2), Inches(6.45), W - Inches(4.4), Inches(0.55),
    "\"DPP is not an IT project. It's not a legal project. It's a product.\"",
    font_size=16, bold=True, color=TEAL, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "As Product Managers, we cannot just view DPP as an IT or Legal burden. We must bridge the physical world of factories with the digital world of consumer UX. To succeed, we must balance Feasibility, Viability, and Desirability — always inside the ring of Regulation.")
slide_number(s, 3)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — THE ICEBERG (Hero Slide)
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, DEEP_BLUE)

# Sky (above water)
rect(s, 0, 0, W, Inches(2.8), RGBColor(0x14, 0x2A, 0x4E))
# Water line
rect(s, 0, Inches(2.8), W, Pt(4), TEAL)
# Ocean (below water)
rect(s, 0, Inches(2.8), W, H - Inches(2.8), DEEP_BLUE)

# Title
box(s, Inches(0.4), Inches(0.15), Inches(9), Inches(0.55),
    "The Iceberg of DPP Complexity", font_size=28, bold=True, color=WHITE)
box(s, Inches(0.4), Inches(0.72), Inches(9), Inches(0.35),
    "What Everyone Sees  vs.  What PMs Must Build", font_size=14, color=TEAL, italic=True)

# ABOVE WATERLINE — tip
rect(s, Inches(4.2), Inches(1.3), Inches(4.8), Inches(1.3), ICE_BLUE)
box(s, Inches(4.3), Inches(1.35), Inches(4.6), Inches(1.2),
    "▲  THE CONSUMER EXPERIENCE  ▲\nQR Code  ·  Smartphone UI  ·  Brand Story",
    font_size=13, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# ABOVE label on left
box(s, Inches(0.3), Inches(1.5), Inches(3.6), Inches(0.5),
    "10% visible", font_size=22, bold=True, color=ICE_BLUE)
box(s, Inches(0.3), Inches(2.0), Inches(3.6), Inches(0.55),
    "\"This is what the\nconference brochure shows\"",
    font_size=12, color=MID_GRAY, italic=True)

# BELOW WATERLINE — layers
layers = [
    (TEAL,                         "① QR Printing on Packaging",   "Industrial speed · supplier constraints · label specs"),
    (RGBColor(0x00, 0x9E, 0x8E),   "② Data Quality in Operations", "Who owns the data? How clean is it? Who validates?"),
    (RGBColor(0x00, 0x78, 0x6E),   "③ Core Data Pipelines",        "ETL · APIs · real-time vs. batch feeds · latency"),
    (RGBColor(0x00, 0x54, 0x4E),   "④ Semantic Data Layers",       "Ontologies · taxonomy · interoperability standards"),
    (NAVY,                          "⑤ Legal Constraints",          "GDPR · Green Claims Directive · IP · 27 markets"),
]
layer_h = Inches(0.72)
for i, (clr, title, sub) in enumerate(layers):
    y = Inches(2.9) + i * (layer_h + Pt(4))
    rect(s, Inches(3.0), y, Inches(9.8), layer_h, clr)
    box(s, Inches(3.15), y + Pt(6), Inches(4.5), layer_h - Pt(8),
        title, font_size=14, bold=True, color=WHITE)
    box(s, Inches(7.7), y + Pt(8), Inches(4.9), layer_h - Pt(10),
        sub, font_size=11, color=ICE_BLUE, italic=True)

# 90% label
box(s, Inches(0.3), Inches(3.5), Inches(2.5), Inches(0.5),
    "90% hidden", font_size=22, bold=True, color=AMBER)
box(s, Inches(0.3), Inches(4.05), Inches(2.5), Inches(0.5),
    "The PM's\nroadmap", font_size=12, color=MID_GRAY, italic=True)

# Quote at bottom
box(s, Inches(0.4), H - Inches(0.65), W - Inches(0.8), Inches(0.5),
    "\"The QR code is the tip. The iceberg is your roadmap.\"",
    font_size=16, bold=True, color=TEAL, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "When people talk about the DPP, they usually focus on the tip of the iceberg: the QR code. But as PMs, we know that building a truly meaningful experience means tackling the massive structure hidden below the surface. What the consumer sees is just the top of a deep, multi-layered tower. Each layer below carries its own complexity, dependencies, and constraints.")
slide_number(s, 4)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Upstream vs Downstream
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Feasibility")
title_line(s, "Upstream vs. Downstream: Two Worlds, One System", size=28)

# Left panel
rect(s, Inches(0.3), Inches(1.4), Inches(5.9), Inches(5.4), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.5), Inches(1.55), Inches(5.5), Inches(0.45),
    "🏭  UPSTREAM — Factory Floor", font_size=17, bold=True, color=AMBER)
rect(s, Inches(0.5), Inches(2.05), Inches(5.5), Pt(2), AMBER)
upstream = [
    "Packaging line speeds: 300–600 units/minute",
    "QR printing: in-house vs. external supplier",
    "Physical constraints: label size, ink, read rates",
    "Cost per unit changes every decision",
    "Industrial printing = CAPEX commitment",
]
for i, bullet in enumerate(upstream):
    box(s, Inches(0.55), Inches(2.2) + i * Inches(0.62), Inches(5.4), Inches(0.55),
        f"▸  {bullet}", font_size=13, color=OFF_WHITE)

# Right panel
rect(s, Inches(6.5), Inches(1.4), Inches(6.5), Inches(5.4), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(6.7), Inches(1.55), Inches(6.1), Inches(0.45),
    "📱  DOWNSTREAM — Marketing & Web", font_size=17, bold=True, color=TEAL)
rect(s, Inches(6.7), Inches(2.05), Inches(6.1), Pt(2), TEAL)
downstream = [
    "Brand storytelling vs. compliance language",
    "Dynamic content per market / per regulation",
    "1st-party data collection opportunity",
    "Consumer trust is fragile — one bad scan kills it",
    "QR = permanent brand channel if done right",
]
for i, bullet in enumerate(downstream):
    box(s, Inches(6.75), Inches(2.2) + i * Inches(0.62), Inches(6.1), Inches(0.55),
        f"▸  {bullet}", font_size=13, color=OFF_WHITE)

# Center tension label
box(s, Inches(5.85), Inches(3.2), Inches(0.7), Inches(1.5),
    "⚡\nTEN\nSION", font_size=12, bold=True, color=AMBER, align=PP_ALIGN.CENTER)

# Wow stat
rect(s, Inches(0.3), Inches(6.85), W - Inches(0.6), Inches(0.48), DEEP_BLUE)
box(s, Inches(0.5), Inches(6.92), W - Inches(1.0), Inches(0.35),
    "\"The tension between these two worlds is where PMs earn their keep.\"",
    font_size=14, bold=True, color=TEAL, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "Below the surface, we are dealing with two different worlds. Upstream: the physical reality of the factory — how do we print a QR code on millions of units without slowing down the line? Downstream: the digital reality — how do brands want to present this data? There is a constant tension between strict regulatory compliance and brand storytelling. Everything is possible, but it is a matter of cost and alignment.")
slide_number(s, 5)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — 4 Layers of Granularity
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Feasibility")
title_line(s, "The 4 Layers of Granularity — How Deep Is Your Iceberg?", size=26)

# Pyramid layers (top = widest at bottom visually, inverted meaning)
layers = [
    (RGBColor(0x00, 0xC4, 0xB4), "① EAN / GTIN / UPC",  "Marketing Layer",  "General product info",         "Low",         "Inches(2.0)", Inches(9.33)),
    (RGBColor(0x00, 0x9E, 0x8E), "② SKU",               "Logistics Layer",  "Stock keeping / variant level", "Medium",      "Inches(2.0)", Inches(8.5)),
    (RGBColor(0xF5, 0xA6, 0x23), "③ Batch",             "Mechanical Layer", "Lot number / recall capability","High",        "Inches(2.0)", Inches(7.5)),
    (RGBColor(0xE8, 0x72, 0x22), "④ Serial",            "Unique Layer",     "Individual item · full traceability","Exponential","Inches(2.0)", Inches(6.0)),
]
layer_h = Inches(0.95)
for i, (clr, id_type, layer_name, desc, complexity, _, lw) in enumerate(layers):
    y = Inches(1.55) + i * (layer_h + Pt(5))
    margin = Inches(0.15) * i
    rect(s, Inches(0.4) + margin, y, W - Inches(0.8) - margin * 2, layer_h, clr)
    box(s, Inches(0.6) + margin, y + Pt(8),  Inches(2.8), layer_h - Pt(14),
        id_type, font_size=16, bold=True, color=NAVY)
    box(s, Inches(3.5), y + Pt(8), Inches(3.0), layer_h - Pt(14),
        layer_name, font_size=14, bold=True, color=NAVY)
    box(s, Inches(6.6), y + Pt(8), Inches(4.5), layer_h - Pt(14),
        desc, font_size=13, color=NAVY)
    rect(s, W - Inches(2.2) - margin, y + Pt(10), Inches(1.6), layer_h - Pt(20),
         NAVY if complexity == "Exponential" else RGBColor(0x1A, 0x2B, 0x4A))
    box(s, W - Inches(2.15) - margin, y + Pt(12), Inches(1.5), layer_h - Pt(22),
        complexity, font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Arrow showing direction
box(s, Inches(0.1), Inches(1.7), Inches(0.25), Inches(3.9),
    "▼\n▼\n▼\n▼", font_size=14, color=AMBER, align=PP_ALIGN.CENTER)
box(s, Inches(0.0), Inches(5.75), Inches(0.4), Inches(0.4),
    "DEEP", font_size=9, bold=True, color=AMBER, align=PP_ALIGN.CENTER)

# Pull quote
rect(s, Inches(0.4), Inches(5.85), W - Inches(0.8), Inches(0.75), DEEP_BLUE)
box(s, Inches(0.65), Inches(5.98), W - Inches(1.3), Inches(0.5),
    "\"Moving from GTIN to Serialized changes your entire industrial model — not just your tech stack.\"",
    font_size=15, bold=True, color=TEAL, italic=True, align=PP_ALIGN.CENTER)

# Wow stat
box(s, Inches(0.4), Inches(6.7), W - Inches(0.8), Inches(0.6),
    "A serialized DPP can double a product's lifetime value via resale & authentication  (Bain & eBay, 2025)",
    font_size=12, color=AMBER, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "This is our core architectural choice. The deeper you go down this iceberg, the more value you unlock — but the cost and complexity grow exponentially. Moving from a static GTIN code to a dynamic Serialized code changes your entire industrial model.")
slide_number(s, 6)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — OPEX vs CAPEX Decision Matrix
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Feasibility")
title_line(s, "Everything Is Possible. Nothing Is Free.", size=30)

# Matrix background
mx, my, mw, mh = Inches(0.5), Inches(1.4), Inches(8.0), Inches(5.5)
rect(s, mx, my, mw, mh, DEEP_BLUE)

# Quadrant dividers
rect(s, mx + mw/2 - Pt(1), my, Pt(2), mh, MID_GRAY)
rect(s, mx, my + mh/2 - Pt(1), mw, Pt(2), MID_GRAY)

# Axis labels
box(s, mx, my - Inches(0.35), mw, Inches(0.3),
    "◄  CAPEX Investment  ►", font_size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)
box(s, mx - Inches(0.45), my + mh/2 - Inches(0.2), Inches(0.4), Inches(0.4),
    "▲\nO\nP\nE\nX\n▼", font_size=9, color=MID_GRAY, align=PP_ALIGN.CENTER)

# Q labels
quadrants = [
    (mx + Inches(0.15),  my + Inches(0.15), TEAL,  "External\nSerialization\nProvider",
     "High OPEX · Low CAPEX\nFast to market · pay-as-you-go\nIdeal: <10M units/year"),
    (mx + mw/2 + Inches(0.15), my + Inches(0.15), AMBER, "Hybrid Model",
     "High OPEX + High CAPEX\nMaximum flexibility\nIdeal: multi-brand portfolio"),
    (mx + Inches(0.15),  my + mh/2 + Inches(0.15), MID_GRAY, "Static QR\n(GTIN only)",
     "Low cost · low value\nCompliance minimum\nRisk: outdated fast"),
    (mx + mw/2 + Inches(0.15), my + mh/2 + Inches(0.15), RGBColor(0x7B, 0x68, 0xEE),
     "In-factory Batch /\nSerial Printing",
     "High CAPEX · Low OPEX at scale\nIdeal: >10M units/year\nFull control & traceability"),
]
for (qx, qy, clr, title, desc) in quadrants:
    box(s, qx, qy, mw/2 - Inches(0.3), Inches(0.6),
        title, font_size=14, bold=True, color=clr)
    box(s, qx, qy + Inches(0.65), mw/2 - Inches(0.3), Inches(1.6),
        desc, font_size=11, color=OFF_WHITE)

# Decision triggers (right panel)
rect(s, Inches(8.8), Inches(1.4), Inches(4.2), Inches(5.5), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(8.95), Inches(1.5), Inches(3.9), Inches(0.45),
    "DECISION TRIGGERS", font_size=13, bold=True, color=TEAL)
triggers = [
    ("Volume > 10M units/year", "→ Evaluate CAPEX"),
    ("Time to market < 18 months", "→ Lean OPEX"),
    ("Recall risk is high", "→ Minimum: Batch"),
    ("Resale / auth use case", "→ Serial is the only answer"),
]
for i, (cond, action) in enumerate(triggers):
    y_t = Inches(2.1) + i * Inches(1.15)
    rect(s, Inches(8.95), y_t, Inches(3.9), Inches(0.95), RGBColor(0x14, 0x2A, 0x4E))
    box(s, Inches(9.1), y_t + Pt(5), Inches(3.6), Inches(0.4),
        cond, font_size=11, color=MID_GRAY)
    box(s, Inches(9.1), y_t + Pt(28), Inches(3.6), Inches(0.35),
        action, font_size=12, bold=True, color=AMBER)

# Callout
box(s, Inches(0.5), H - Inches(0.6), Inches(8.0), Inches(0.45),
    "\"The right answer depends on your volume, your timeline, and your ambition — not your tech team's preference.\"",
    font_size=12, bold=True, italic=True, color=TEAL, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "Everything is technically possible; it is just a matter of cost. When assessing a solution, PMs must ask the hard questions: Do we invest heavy CAPEX to equip our factories for batch-level printing? Or do we accept a higher yearly OPEX by using external providers for item-level serialization? Your solution is always a strategic trade-off.")
slide_number(s, 7)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Viability: Why Consumers Care
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Viability")
title_line(s, "The Business Case Is Already There", size=30)

motives = [
    ("87%",  "of consumers expect\ndetailed supply\nchain info",    "EASY ACCESS",    "NielsenIQ, 2024",    TEAL),
    ("56%",  "say authentication\nis the #1 DPP\nfeature they want","AUTHENTICITY",  "Certilogo, 2024",    AMBER),
    ("71%",  "say DPP adoption\nwould increase\ntheir brand trust", "TRUST",          "Cirpass-2, 2024",    RGBColor(0x7B,0x68,0xEE)),
    ("2×",   "product lifetime\nvalue unlocked via\nresale & auth",  "RESALE VALUE",  "Bain & eBay, 2025",  RGBColor(0xE8,0x72,0x22)),
    ("1st",  "party data channel\nopened by every\nQR scan",        "CRM ENGINE",     "L'Oréal internal",   ICE_BLUE),
]
card_w = Inches(2.45)
card_h = Inches(4.5)
gap = Inches(0.15)
start_x = Inches(0.35)

for i, (num, desc, label, source, clr) in enumerate(motives):
    x = start_x + i * (card_w + gap)
    rect(s, x, Inches(1.4), card_w, card_h, RGBColor(0x0D, 0x1E, 0x35))
    rect(s, x, Inches(1.4), card_w, Pt(4), clr)
    box(s, x + Inches(0.1), Inches(1.55), card_w - Inches(0.2), Inches(0.3),
        label, font_size=10, bold=True, color=clr, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.05), Inches(1.9), card_w - Inches(0.1), Inches(1.0),
        num, font_size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.1), Inches(2.95), card_w - Inches(0.2), Inches(1.8),
        desc, font_size=12, color=OFF_WHITE, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.1), Inches(4.95), card_w - Inches(0.2), Inches(0.5),
        source, font_size=9, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)

# Headline
rect(s, Inches(0.35), Inches(6.1), W - Inches(0.7), Inches(0.9), DEEP_BLUE)
box(s, Inches(0.55), Inches(6.2), W - Inches(1.1), Inches(0.65),
    "\"DPP is not a cost center. It is a customer acquisition and retention engine.\"",
    font_size=18, bold=True, color=TEAL, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "Why build this? Because the customer demands it. 87% of consumers expect detailed supply chain info. Authentication is the #1 requested DPP feature. 71% say DPPs would increase their brand trust. And a serialized DPP can double a product's lifetime value through resale. This is not compliance — it is a retention engine.")
slide_number(s, 8)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — GS1 Standard
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Viability")
title_line(s, "The 50-Year-Old Barcode Is Dead. Long Live the Digital Link.", size=24)

# Left: old barcode concept
rect(s, Inches(0.4), Inches(1.5), Inches(5.5), Inches(4.5), DEEP_BLUE)
box(s, Inches(0.6), Inches(1.65), Inches(5.1), Inches(0.4),
    "TRADITIONAL BARCODE", font_size=13, bold=True, color=MID_GRAY, align=PP_ALIGN.CENTER)
# barcode visual (vertical lines simulation)
for j in range(22):
    lw = Pt(3) if j % 3 != 0 else Pt(6)
    rect(s, Inches(1.2) + j * Inches(0.14), Inches(2.2), lw, Inches(1.5), MID_GRAY)
box(s, Inches(0.6), Inches(3.85), Inches(5.1), Inches(0.35),
    "Checkout scanner → reads price. Full stop.", font_size=12, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)
box(s, Inches(0.6), Inches(4.3), Inches(5.1), Inches(1.4),
    "✗  Static — content never changes\n✗  Proprietary — no interoperability\n✗  Invisible to smartphones\n✗  50-year-old infrastructure",
    font_size=13, color=RGBColor(0xFF, 0x66, 0x66))

# Arrow
box(s, Inches(6.0), Inches(3.1), Inches(0.8), Inches(0.5),
    "  ➜", font_size=32, bold=True, color=TEAL, align=PP_ALIGN.CENTER)

# Right: GS1 Digital Link
rect(s, Inches(6.9), Inches(1.5), Inches(6.1), Inches(4.5), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(7.1), Inches(1.65), Inches(5.7), Inches(0.4),
    "GS1 DIGITAL LINK QR", font_size=13, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
# QR grid simulation
for row in range(8):
    for col in range(8):
        import random; random.seed(row*8+col)
        if random.random() > 0.45:
            rect(s, Inches(8.4) + col * Inches(0.27), Inches(2.1) + row * Inches(0.25),
                 Inches(0.22), Inches(0.2), TEAL)
box(s, Inches(7.1), Inches(3.85), Inches(5.7), Inches(0.35),
    "Checkout scanner → reads price  ✓\nSmartphone → dynamic web experience  ✓",
    font_size=11, color=OFF_WHITE, italic=True, align=PP_ALIGN.CENTER)
box(s, Inches(7.1), Inches(4.3), Inches(5.7), Inches(1.4),
    "✓  No app required — native camera\n✓  Interoperable across all EU systems\n✓  One physical code → infinite destinations\n✓  Packaging becomes a permanent channel",
    font_size=13, color=TEAL)

# Wow moment
rect(s, Inches(0.4), Inches(6.15), W - Inches(0.8), Inches(1.05), DEEP_BLUE)
box(s, Inches(0.6), Inches(6.25), W - Inches(1.2), Inches(0.8),
    "\"The GS1 Digital Link is not a QR code. It is a URL embedded in a QR code.\n"
    "The product page never expires. You can update it without touching the packaging.\"",
    font_size=14, bold=True, color=WHITE, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "To make DPP viable at scale, we need a universal standard. Enter the GS1 Digital Link. It replaces the 50-year-old barcode. A scanner at the checkout reads the price, but a consumer scanning with a smartphone is routed to a dynamic web experience. One scan, infinite possibilities.")
slide_number(s, 9)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — Trust / EBS Consortium
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Viability")
title_line(s, "Why Third-Party Validation Is Non-Negotiable", size=28)

# Stat hook
rect(s, Inches(0.4), Inches(1.4), W - Inches(0.8), Inches(0.75), DEEP_BLUE)
box(s, Inches(0.6), Inches(1.5), W - Inches(1.2), Inches(0.55),
    "73% of consumers distrust brand-owned sustainability claims  (Edelman Trust Barometer)",
    font_size=16, bold=True, color=AMBER, align=PP_ALIGN.CENTER)

# Three columns
cols = [
    (RGBColor(0xFF, 0x44, 0x44), "WITHOUT\nTHIRD-PARTY",
     ["Fragmented green claims", "Greenwashing risk", "Regulatory exposure", "Consumer skepticism", "No standardization"]),
    (TEAL, "THE EBS CONSORTIUM",
     ["Industry-wide methodology", "Science-based scoring", "EU-aligned framework", "Independent auditing", "Harmonized A–E scale"]),
    (RGBColor(0x44, 0xCC, 0x88), "THE RESULT",
     ["Brand equity + compliance", "Automated & auditable", "Replaces confusing jargon", "Builds lasting consumer trust", "Scalable across portfolio"]),
]
col_w = Inches(3.9)
for i, (clr, title, items) in enumerate(cols):
    x = Inches(0.4) + i * (col_w + Inches(0.25))
    rect(s, x, Inches(2.35), col_w, Inches(4.5), RGBColor(0x0D, 0x1E, 0x35))
    rect(s, x, Inches(2.35), col_w, Pt(4), clr)
    box(s, x + Inches(0.15), Inches(2.5), col_w - Inches(0.3), Inches(0.6),
        title, font_size=15, bold=True, color=clr, align=PP_ALIGN.CENTER)
    for j, item in enumerate(items):
        box(s, x + Inches(0.2), Inches(3.25) + j * Inches(0.62), col_w - Inches(0.4), Inches(0.55),
            f"→  {item}", font_size=12, color=OFF_WHITE)

# EBS description
box(s, Inches(0.4), H - Inches(0.65), W - Inches(0.8), Inches(0.5),
    "EBS: Eco Beauty Score Consortium — science-based A–E environmental scoring for beauty products, live on L'Oréal packaging",
    font_size=11, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "Viability relies heavily on trust. Consumers are skeptical of brand-owned green claims. That's why we joined the EBS Consortium — an industry-wide, science-based methodology aligned with the EU. It provides unbiased, transparent, and correct information. Independent methodology equals credibility that marketing cannot manufacture.")
slide_number(s, 10)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — EBS at L'Oréal: From Pilot to Scale
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Viability — Case Study")
title_line(s, "EBS at L'Oréal: What Industrial-Scale DPP Actually Looks Like", size=24)

# Timeline
timeline_items = [
    ("2013", "Sustainability\nambition set", MID_GRAY),
    ("2017", "SPOT ecodesign\ntool goes live",  ICE_BLUE),
    ("2020", "PIL score live\nEBS Consortium\ncreated",  TEAL),
    ("2021", "EBS goes live\nA–E scoring on\npackaging",  AMBER),
    ("2026", "DPP mandatory\n(textiles, batteries)\nScaling globally", RGBColor(0xE8,0x72,0x22)),
]
tl_y = Inches(1.6)
tl_h = Inches(0.1)
rect(s, Inches(0.5), tl_y, W - Inches(1.0), tl_h, MID_GRAY)

step_w = (W - Inches(1.0)) / (len(timeline_items) - 1)
for i, (year, label, clr) in enumerate(timeline_items):
    x = Inches(0.5) + i * step_w
    rect(s, x - Inches(0.12), tl_y - Inches(0.12), Inches(0.24), Inches(0.34), clr)
    box(s, x - Inches(0.9), tl_y + Inches(0.3), Inches(1.8), Inches(0.4),
        year, font_size=14, bold=True, color=clr, align=PP_ALIGN.CENTER)
    box(s, x - Inches(0.9), tl_y + Inches(0.75), Inches(1.8), Inches(1.0),
        label, font_size=11, color=OFF_WHITE, align=PP_ALIGN.CENTER)

# EBS A-E score cards
box(s, Inches(0.4), Inches(3.05), W - Inches(0.8), Inches(0.4),
    "THE ECO BEAUTY SCORE — A to E Rating System", font_size=14, bold=True, color=TEAL)
grades = [
    ("A", RGBColor(0x00, 0xAA, 0x44), "Best in class\nlowest impact"),
    ("B", RGBColor(0x66, 0xBB, 0x33), "Good\nperformance"),
    ("C", RGBColor(0xFF, 0xCC, 0x00), "Average\nimpact"),
    ("D", RGBColor(0xFF, 0x88, 0x00), "Room for\nimprovement"),
    ("E", RGBColor(0xEE, 0x33, 0x33), "High impact\nfocus area"),
]
gw = Inches(2.4)
gh = Inches(2.4)
for i, (grade, clr, desc) in enumerate(grades):
    x = Inches(0.4) + i * (gw + Inches(0.12))
    rect(s, x, Inches(3.55), gw, gh, clr)
    box(s, x, Inches(3.6), gw, Inches(1.2),
        grade, font_size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.1), Inches(4.8), gw - Inches(0.2), Inches(1.0),
        desc, font_size=11, color=WHITE, align=PP_ALIGN.CENTER)

# Quote
rect(s, Inches(0.4), Inches(6.15), W - Inches(0.8), Inches(0.85), DEEP_BLUE)
box(s, Inches(0.6), Inches(6.25), W - Inches(1.2), Inches(0.65),
    "\"We didn't wait for the regulation. We moved first — and it gave us 3 years of learning before our competitors were even in the room.\"",
    font_size=14, bold=True, italic=True, color=WHITE, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "We implemented EBS via a scalable mini-program. It replaces fragmented, confusing jargon with a clear, harmonized A to E score. It's automated, unbiased, and builds immense brand equity across our portfolio. Moving first gave us a 3-year learning advantage.")
slide_number(s, 11)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Desirability: Brand Language
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Desirability")
title_line(s, "One Data Backbone. Infinite Brand Expressions.", size=28)

# Left phone: La Roche-Posay style
rect(s, Inches(0.5), Inches(1.5), Inches(4.0), Inches(5.3), RGBColor(0x00, 0x3A, 0x70))
box(s, Inches(0.65), Inches(1.65), Inches(3.7), Inches(0.4),
    "LA ROCHE-POSAY", font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
rect(s, Inches(0.65), Inches(2.1), Inches(3.7), Inches(0.03), WHITE)
box(s, Inches(0.65), Inches(2.25), Inches(3.7), Inches(3.8),
    "Clinical. Dermatologist-tested.\nEcoBeautyScore: A\n\n📋 Ingredients list\n🧪 Dermatology tested\n🌿 Eco-formula certified\n♻️ Recyclable packaging\n🏥 Dermatologist recommendations",
    font_size=12, color=ICE_BLUE)
box(s, Inches(0.65), Inches(6.3), Inches(3.7), Inches(0.3),
    "Clinical · Trusted · Expert", font_size=10, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)

# Right phone: Garnier style
rect(s, Inches(4.9), Inches(1.5), Inches(4.0), Inches(5.3), RGBColor(0x1A, 0x4A, 0x1A))
box(s, Inches(5.05), Inches(1.65), Inches(3.7), Inches(0.4),
    "GARNIER", font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
rect(s, Inches(5.05), Inches(2.1), Inches(3.7), Inches(0.03), TEAL)
box(s, Inches(5.05), Inches(2.25), Inches(3.7), Inches(3.8),
    "Natural. Green. Committed.\nEcoBeautyScore: B\n\n🌱 Natural ingredients\n♻️ How to recycle near you\n🌍 Carbon footprint breakdown\n💚 Our planet commitments\n📍 Geolocated recycling map",
    font_size=12, color=RGBColor(0xAA, 0xDD, 0xAA))
box(s, Inches(5.05), Inches(6.3), Inches(3.7), Inches(0.3),
    "Natural · Accessible · Green", font_size=10, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)

# "Same data" connector
box(s, Inches(4.55), Inches(3.75), Inches(0.4), Inches(0.5),
    "=", font_size=24, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
box(s, Inches(4.3), Inches(4.3), Inches(0.9), Inches(0.5),
    "Same\ndata", font_size=9, color=MID_GRAY, align=PP_ALIGN.CENTER, italic=True)

# Right: 3 principles
rect(s, Inches(9.2), Inches(1.5), Inches(3.8), Inches(5.3), DEEP_BLUE)
box(s, Inches(9.35), Inches(1.65), Inches(3.5), Inches(0.4),
    "3 DESIGN LAYERS", font_size=13, bold=True, color=TEAL)
principles = [
    (TEAL,  "Compliance Layer",  "Standardized · auditable\ninteroperable"),
    (AMBER, "Brand Layer",       "Visual DNA · tone of voice\ncontent strategy"),
    (RGBColor(0x7B,0x68,0xEE), "Engagement Layer", "Dynamic · contextual\npersonalized"),
]
for i, (clr, title, desc) in enumerate(principles):
    y = Inches(2.2) + i * Inches(1.55)
    rect(s, Inches(9.35), y, Inches(3.5), Inches(1.35), RGBColor(0x14, 0x2A, 0x4E))
    rect(s, Inches(9.35), y, Pt(5), Inches(1.35), clr)
    box(s, Inches(9.55), y + Pt(8), Inches(3.1), Inches(0.4),
        title, font_size=13, bold=True, color=clr)
    box(s, Inches(9.55), y + Pt(32), Inches(3.1), Inches(0.6),
        desc, font_size=11, color=OFF_WHITE)

# PM Insight quote
rect(s, Inches(0.4), H - Inches(0.65), W - Inches(0.8), Inches(0.5), DEEP_BLUE)
box(s, Inches(0.6), H - Inches(0.56), W - Inches(1.2), Inches(0.38),
    "\"The data is the same. The regulation is the same. The experience must feel like the brand — or consumers won't trust it.\"",
    font_size=13, bold=True, italic=True, color=TEAL, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "Compliance data is dry. Our job is to make it desirable. The DPP must speak the language of the brand, aligning perfectly with its visual DNA and tone of voice. We built one robust data backbone, but allow for infinite brand customizations.")
slide_number(s, 12)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 13 — Immersive DPP Experiences
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Desirability")
title_line(s, "From Information to Experience", size=30)

experiences = [
    ("💄", "Virtual Try-On", "VTO",
     "Scan → see the lipstick shade\non your face in real time.\nThe product sells itself.", TEAL),
    ("💇", "Hair Diagnostic", "PERSONALIZATION",
     "Scan → personalized hair care\nroutine based on exact SKU.\nUpsell without pushing.", AMBER),
    ("🎬", "How to Use", "TUTORIALS",
     "Scan → tutorial video linked\nto this exact product variant.\nReduce returns by 40%.", RGBColor(0x7B,0x68,0xEE)),
    ("♻️", "How to Recycle", "SUSTAINABILITY",
     "Scan → geolocated recycling\ninstructions for your city.\nTurn compliance into care.", RGBColor(0x44,0xCC,0x88)),
]
card_w = Inches(3.05)
for i, (icon, title, tag, desc, clr) in enumerate(experiences):
    x = Inches(0.35) + i * (card_w + Inches(0.2))
    rect(s, x, Inches(1.45), card_w, Inches(5.3), DEEP_BLUE)
    rect(s, x, Inches(1.45), card_w, Pt(4), clr)
    box(s, x + Inches(0.1), Inches(1.55), card_w - Inches(0.2), Inches(0.3),
        tag, font_size=9, bold=True, color=clr)
    box(s, x, Inches(1.9), card_w, Inches(0.9),
        icon, font_size=36, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.1), Inches(2.9), card_w - Inches(0.2), Inches(0.45),
        title, font_size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    box(s, x + Inches(0.15), Inches(3.45), card_w - Inches(0.3), Inches(3.0),
        desc, font_size=12, color=OFF_WHITE, align=PP_ALIGN.CENTER)

# Callout + stat
rect(s, Inches(0.35), Inches(6.85), W - Inches(0.7), Inches(0.5), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.55), Inches(6.92), W - Inches(1.1), Inches(0.35),
    "\"We turned a compliance QR code into a loyalty mechanic. Every scan is a brand touchpoint we now own.\"  — ~4% session A/B exposure already generating measurable uplift",
    font_size=12, bold=True, italic=True, color=TEAL, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "We don't just show a digital ingredient list. We use the DPP as a gateway to delight the customer. Based on the product scanned, the experience changes: Virtual Try-On enhances the product before they even use it. Hair Diagnostic personalizes the routine. How to Use links to the exact SKU tutorial. How to Recycle gives geolocated instructions.")
slide_number(s, 13)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 14 — Test Fast: The Placebo Method
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Method")
title_line(s, "Test Fast, Think Big: The Placebo Method", size=28)

# Left: Placebo Pilot
rect(s, Inches(0.4), Inches(1.45), Inches(5.8), Inches(5.1), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.6), Inches(1.6), Inches(5.4), Inches(0.45),
    "STAGE 1 — PLACEBO PILOT", font_size=14, bold=True, color=MID_GRAY)
rect(s, Inches(0.6), Inches(2.1), Inches(5.4), Pt(2), MID_GRAY)
box(s, Inches(0.6), Inches(2.25), Inches(5.4), Inches(0.8),
    "🏷️  Sticker QR on prototype packaging\n🔗  Routes to a simple landing page", font_size=14, color=OFF_WHITE)
box(s, Inches(0.6), Inches(3.15), Inches(5.4), Inches(2.9),
    "What you learn:\n▸  Do consumers actually scan?\n▸  What do they want to see?\n▸  Where do they drop off?\n▸  Is the business case real?\n\nCost: Near zero CAPEX\nTimeline: 2–4 weeks",
    font_size=12, color=OFF_WHITE)

# Arrow
box(s, Inches(6.3), Inches(3.5), Inches(0.7), Inches(0.5),
    "➜", font_size=32, bold=True, color=TEAL)

# Right: Industrial Scale
rect(s, Inches(7.1), Inches(1.45), Inches(5.9), Inches(5.1), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(7.3), Inches(1.6), Inches(5.5), Inches(0.45),
    "STAGE 2 — INDUSTRIAL SCALE", font_size=14, bold=True, color=TEAL)
rect(s, Inches(7.3), Inches(2.1), Inches(5.5), Pt(2), TEAL)
box(s, Inches(7.3), Inches(2.25), Inches(5.5), Inches(0.8),
    "🏭  Serialized QR on live production line\n🔗  Connected to full data pipeline", font_size=14, color=OFF_WHITE)
box(s, Inches(7.3), Inches(3.15), Inches(5.5), Inches(2.9),
    "What you've validated:\n▸  Consumer hypothesis: proven\n▸  Business case: funded\n▸  Tech architecture: decided\n▸  Granularity level: chosen\n\nCost: Justified CAPEX / OPEX\nTimeline: Months, not years",
    font_size=12, color=OFF_WHITE)

# 3 Placebo principles
rect(s, Inches(0.4), Inches(6.65), W - Inches(0.8), Inches(0.65), DEEP_BLUE)
box(s, Inches(0.6), Inches(6.75), W - Inches(1.2), Inches(0.45),
    "\"We tested the hypothesis with a sticker and a landing page. We validated the business case before we spent a single euro on industrial integration.\"",
    font_size=13, bold=True, italic=True, color=TEAL, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "You don't need a full DPP to learn everything about one. Ship a lightweight test before committing to infrastructure. Measure consumer behavior with zero CAPEX. Use data to justify — or kill — the business case before the tech build. We called ours the Placebo test.")
slide_number(s, 14)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 15 — Key Takeaways
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, NAVY)
teal_rule(s)
section_header(s, "Conclusion")
title_line(s, "What to Take Back to Your Team Tomorrow", size=28)

takeaways = [
    ("01", TEAL, "Know Your Iceberg Depth",
     "GTIN → SKU → Batch → Serial.\nEach level is a strategic decision, not a technical one.\nAlign with your volume, your timeline, your ambition."),
    ("02", AMBER, "Build for Standards, Not One Regulation",
     "GS1 Digital Link + EBS Consortium = interoperable, future-proof, trusted.\nDon't build proprietary — build connected.\nThe standard outlasts the regulation."),
    ("03", RGBColor(0x7B,0x68,0xEE), "Test First. Scale Fast. Delight Always.",
     "The Placebo method works. Start with the consumer hypothesis.\nValidate with data. Then — and only then — commit to the industrial model.\nTurn compliance into your strongest retention tool."),
]
for i, (num, clr, title, desc) in enumerate(takeaways):
    y = Inches(1.5) + i * Inches(1.75)
    rect(s, Inches(0.4), y, W - Inches(0.8), Inches(1.6), RGBColor(0x0D, 0x1E, 0x35))
    rect(s, Inches(0.4), y, Pt(5), Inches(1.6), clr)
    box(s, Inches(0.65), y + Inches(0.08), Inches(0.6), Inches(0.65),
        num, font_size=28, bold=True, color=clr)
    box(s, Inches(1.35), y + Inches(0.08), Inches(4.0), Inches(0.5),
        title, font_size=17, bold=True, color=WHITE)
    box(s, Inches(1.35), y + Inches(0.62), W - Inches(2.2), Inches(0.9),
        desc, font_size=12, color=OFF_WHITE)

# Closing stat
rect(s, Inches(0.4), Inches(6.8), W - Inches(0.8), Inches(0.55), TEAL)
box(s, Inches(0.6), Inches(6.88), W - Inches(1.2), Inches(0.38),
    "\"46% of brands have no DPP plan. The early movers are writing the rules. Which side of that number are you on?\"",
    font_size=14, bold=True, color=NAVY, italic=True, align=PP_ALIGN.CENTER)

add_speaker_notes(s, "To summarize: 1. Understand your iceberg of Feasibility — Batch vs. Serial, OPEX vs. CAPEX. 2. Build for Viability using open standards like GS1 and trusted consortiums like EBS. 3. Drive Desirability by testing fast and delighting customers with immersive experiences. Turn compliance into your strongest customer retention tool.")
slide_number(s, 15)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 16 — Q&A / Thank You
# ══════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s, DEEP_BLUE)
rect(s, 0, H - Inches(1.2), W, Inches(1.2), TEAL)

box(s, Inches(0.6), Inches(1.0), Inches(8.0), Inches(1.0),
    "Let's Talk DPP", font_size=44, bold=True, color=WHITE)
box(s, Inches(0.6), Inches(2.1), Inches(8.0), Inches(0.45),
    "Gal Marom  ·  Product Manager  ·  L'Oréal", font_size=18, color=TEAL)

# Panel info
rect(s, Inches(0.6), Inches(2.85), Inches(8.2), Inches(2.1), RGBColor(0x0D, 0x1E, 0x35))
box(s, Inches(0.8), Inches(2.98), Inches(7.8), Inches(0.38),
    "PANEL — March 26th  |  16:20–17:00 CET  |  Moderator: Roxy Swails", font_size=12, bold=True, color=MID_GRAY)
box(s, Inches(0.8), Inches(3.42), Inches(7.8), Inches(1.35),
    "\"Digital Product Passports as Strategic Infrastructure:\n"
    "Unlocking Regulatory Readiness, Circular Innovation,\n"
    "and Value Chain Integration at Scale\"",
    font_size=14, italic=True, color=OFF_WHITE)

# Conversation starters
box(s, Inches(0.6), Inches(5.15), Inches(8.2), Inches(0.38),
    "CONVERSATION STARTERS:", font_size=12, bold=True, color=TEAL)
starters = [
    "What's your current granularity level — GTIN, SKU, Batch, or Serial?",
    "Where's your biggest iceberg layer — upstream printing or downstream data quality?",
    "Have you run a Placebo test yet?",
]
for i, q in enumerate(starters):
    box(s, Inches(0.6), Inches(5.6) + i * Inches(0.45), Inches(8.2), Inches(0.38),
        f"→  {q}", font_size=13, color=OFF_WHITE)

# Right: QR placeholder
rect(s, Inches(9.5), Inches(1.8), Inches(3.3), Inches(3.3), RGBColor(0x0D, 0x1E, 0x35))
for row in range(9):
    for col in range(9):
        import random; random.seed(row*9+col+99)
        if random.random() > 0.4:
            rect(s, Inches(9.7) + col * Inches(0.31), Inches(2.0) + row * Inches(0.29),
                 Inches(0.26), Inches(0.24), WHITE)
box(s, Inches(9.5), Inches(5.2), Inches(3.3), Inches(0.4),
    "LinkedIn / Contact", font_size=12, color=MID_GRAY, align=PP_ALIGN.CENTER, italic=True)

# Bottom bar
box(s, Inches(0.5), H - Inches(1.05), Inches(8.0), Inches(0.45),
    "Thank you  ·  Berlin DPP Conference 2026  ·  #DigitalProductPassport",
    font_size=14, bold=True, color=NAVY)

add_speaker_notes(s, "Thank you for your time. I'd love to take your questions. Three things to ask your team this week: What granularity level are you building at? Where is your biggest iceberg layer? And have you run a Placebo test yet?")
slide_number(s, 16)


# ─── Save ─────────────────────────────────────────────────────────────────────
output_path = "/Users/galmarom/claude/DPP-conference/DPP-Berlin-Presentation.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
print(f"Slides: {len(prs.slides)}")
