"""
DPP Berlin Conference — EDITORIAL style PPTX generator
Output: /Users/galmarom/claude/DPP-conference/DPP-Berlin-Editorial.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Color palette ──────────────────────────────────────────────────────────────
ED_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
ED_BLACK  = RGBColor(0x1A, 0x1A, 0x1A)
ED_GRAY   = RGBColor(0x6B, 0x7A, 0x8D)
ED_LGRAY  = RGBColor(0xF0, 0xF2, 0xF5)
ED_GREEN  = RGBColor(0x2B, 0x78, 0x44)
ED_BLUE   = RGBColor(0x02, 0x63, 0x9C)
ED_NAVY   = RGBColor(0x20, 0x2D, 0x5F)
ED_LINE   = RGBColor(0xCC, 0xD4, 0xDE)
ED_LGOLD  = RGBColor(0xF5, 0xF0, 0xE8)
ED_RED    = RGBColor(0xC0, 0x39, 0x2B)

SW = 13.33   # slide width  inches
SH = 7.50    # slide height inches

prs = Presentation()
prs.slide_width  = Inches(SW)
prs.slide_height = Inches(SH)
BLANK = prs.slide_layouts[6]

# ── Helpers ────────────────────────────────────────────────────────────────────

def add_rect(slide, x, y, w, h, fill=None, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.line.fill.background()
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        if line_width:
            shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, text, x, y, w, h,
             size=14, bold=False, italic=False,
             color=ED_BLACK, align=PP_ALIGN.LEFT,
             wrap=True, v_anchor=None):
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = txb.text_frame
    tf.word_wrap = wrap
    if v_anchor:
        tf.vertical_anchor = v_anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_text_box(slide, paragraphs, x, y, w, h,
                 size=14, bold=False, color=ED_BLACK,
                 align=PP_ALIGN.LEFT, wrap=True):
    """paragraphs: list of (text, size, bold, italic, color)"""
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = txb.text_frame
    tf.word_wrap = wrap
    first = True
    for item in paragraphs:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        txt, sz, bd, it, col = item
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(sz)
        run.font.bold = bd
        run.font.italic = it
        run.font.color.rgb = col
    return txb

def add_bg(slide, color=ED_WHITE):
    add_rect(slide, 0, 0, SW, SH, fill=color)

def add_footer(slide, num, left_text="Digital Product Passport — Berlin 2026"):
    add_rect(slide, 0, 7.1, SW, 0.02, fill=ED_LINE)
    add_text(slide, left_text, 0.3, 7.15, 9, 0.3,
             size=10, color=ED_GRAY)
    add_text(slide, str(num), SW - 0.55, 7.15, 0.4, 0.3,
             size=10, color=ED_GRAY, align=PP_ALIGN.RIGHT)

def add_category(slide, label, x=0.7, y=0.5):
    add_text(slide, label.upper(), x, y, 9, 0.3,
             size=11, bold=True, color=ED_GRAY)

def add_title_rule(slide, y=1.55):
    add_rect(slide, 0.7, y, SW - 1.0, 0.02, fill=ED_LINE)

def add_slide_title(slide, title, x=0.7, y=0.78, w=11.5, size=34,
                    color=ED_NAVY, bold=True):
    add_text(slide, title, x, y, w, 0.7,
             size=size, bold=bold, color=color)

def panel_card(slide, x, y, w, h, strip_color, strip_w=0.08,
               fill=None):
    """Draw an ED_LGRAY panel with a left accent strip."""
    fc = fill if fill else ED_LGRAY
    add_rect(slide, x, y, w, h, fill=fc)
    add_rect(slide, x, y, strip_w, h, fill=strip_color)

def add_notes(slide, text):
    notes = slide.notes_slide
    tf = notes.notes_text_frame
    tf.text = text

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════════
def slide_01():
    sld = prs.slides.add_slide(BLANK)
    # Full navy background
    add_bg(sld, ED_NAVY)
    # Green left accent strip
    add_rect(sld, 0, 0, 0.5, SH, fill=ED_GREEN)
    # Title
    add_text(sld, "Digital Product Passport\nfor Product Managers",
             0.85, 1.1, 9.5, 1.8,
             size=44, bold=True, color=ED_WHITE)
    # Subtitle
    add_text(sld, "Turning Compliance into Customer Value",
             0.85, 3.05, 9.5, 0.5,
             size=20, italic=True, color=ED_LINE)
    # Wow stat box
    panel_card(sld, 0.85, 3.8, 10.5, 1.55, ED_GREEN, strip_w=0.1, fill=ED_LGOLD)
    add_text(sld, "62.5 BILLION", 1.1, 3.95, 4.5, 0.55,
             size=36, bold=True, color=ED_GREEN)
    add_text(sld,
             "passports required by 2030 — in textiles alone.\n"
             "Every product you buy in the EU will carry a Digital Product Passport.",
             1.1, 4.52, 10.0, 0.75,
             size=13, color=ED_BLACK)
    # Bottom bar
    add_rect(sld, 0, 6.9, SW, 0.35, fill=ED_GREEN)
    add_text(sld, "Gal Marom  |  L'Oréal  |  DPP Conference Berlin, March 2026",
             0.6, 6.93, 12.0, 0.28,
             size=11, color=ED_WHITE)
    add_notes(sld,
        "Open with the stat — pause after saying '62.5 billion'. "
        "Let it land. Then ask: 'Who in this room has a plan for that?' "
        "Most hands won't go up. That's your opening.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — The Clock Is Running
# ══════════════════════════════════════════════════════════════════════════════
def slide_02():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "CONTEXT")
    add_slide_title(sld, "The Clock Is Running", y=0.65)
    add_title_rule(sld, y=1.45)

    # Timeline bar
    add_rect(sld, 0.7, 1.65, 11.5, 0.08, fill=ED_LINE)
    milestones = [
        (0.7,   "2024", "Preparation"),
        (3.3,   "2025", "Batteries &\nElectronics"),
        (5.9,   "2026", "Textiles\nbegin"),
        (8.5,   "2027–28", "Consumer goods\ndelegated acts"),
        (11.2,  "2030", "ESPR full\ncoverage"),
    ]
    for mx, yr, lbl in milestones:
        col = ED_GREEN if yr == "2030" else ED_NAVY
        add_rect(sld, mx - 0.07, 1.58, 0.14, 0.22, fill=col)
        add_text(sld, yr,  mx - 0.4, 1.88, 0.9, 0.25,
                 size=11, bold=True, color=col, align=PP_ALIGN.CENTER)
        add_text(sld, lbl, mx - 0.55, 2.15, 1.1, 0.45,
                 size=10, color=ED_GRAY, align=PP_ALIGN.CENTER)

    # 3 stat cards
    cards = [
        ("62.5B", "passports in textiles by 2030", ED_GREEN),
        ("$1.59B", "tech spend forecast for DPP", ED_BLUE),
        ("46%", "of brands have no DPP plan today", ED_NAVY),
    ]
    cx = 0.7
    for stat, lbl, col in cards:
        add_rect(sld, cx, 2.75, 3.6, 1.45, fill=ED_LGRAY)
        add_rect(sld, cx, 2.75, 3.6, 0.1, fill=col)
        add_text(sld, stat, cx + 0.15, 2.9, 3.3, 0.72,
                 size=36, bold=True, color=col)
        add_text(sld, lbl,  cx + 0.15, 3.62, 3.3, 0.5,
                 size=12, color=ED_GRAY)
        cx += 3.88

    # Quote panel
    panel_card(sld, 0.7, 4.38, 11.5, 0.92, ED_NAVY, strip_w=0.12)
    add_text(sld,
             '"2030 is not a future problem. From an industrial standpoint, '
             '2030 is tomorrow."',
             1.0, 4.48, 11.0, 0.75,
             size=15, bold=True, italic=True, color=ED_NAVY)

    add_footer(sld, 2)
    add_notes(sld,
        "Waiting is the most expensive strategy in the room. "
        "ESPR covers nearly all product categories — food, feed and pharma are the only exceptions. "
        "46% of brands surveyed in 2026 (n=201) have no concrete DPP adoption plan.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — PM Framework
# ══════════════════════════════════════════════════════════════════════════════
def slide_03():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "FRAMEWORK")
    add_slide_title(sld, "How Product Managers See DPP", y=0.65)
    add_title_rule(sld, y=1.45)

    # Three circles (ovals) overlapping Venn style
    # Feasibility — top left
    circ_data = [
        (1.6,  1.6, 3.8, 2.6, ED_GREEN, "FEASIBILITY", "Can we build it?\nAt what cost?"),
        (7.1,  1.6, 3.8, 2.6, ED_BLUE,  "VIABILITY",   "Does it create value?\nFor whom?"),
        (4.35, 3.35, 3.8, 2.6, ED_NAVY, "DESIRABILITY", "Do consumers want it?\nWill they use it?"),
    ]
    for cx, cy, cw, ch, col, title, sub in circ_data:
        shape = sld.shapes.add_shape(9,  # oval = MSO_SHAPE_TYPE.OVAL = 9... actually use auto shape
                                     Inches(cx), Inches(cy), Inches(cw), Inches(ch))
        shape.fill.solid()
        shape.fill.fore_color.rgb = col
        shape.line.fill.background()
        # Transparency-like effect: use lighter version via opacity isn't easy in pptx;
        # we'll just draw filled circles and layer text on top
        tf = shape.text_frame
        tf.word_wrap = True
        from pptx.enum.text import MSO_ANCHOR
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = title
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = ED_WHITE
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(11)
        r2.font.color.rgb = ED_WHITE

    # Center label
    add_rect(sld, 4.55, 2.85, 3.5, 0.55, fill=ED_WHITE)
    add_text(sld, "The DPP", 4.55, 2.87, 3.5, 0.5,
             size=13, bold=True, color=ED_NAVY, align=PP_ALIGN.CENTER)

    # Callout
    panel_card(sld, 0.7, 6.0, 11.5, 0.72, ED_GREEN, strip_w=0.12)
    add_text(sld,
             '"DPP is not an IT project. It\'s not a legal project. It\'s a product."',
             1.0, 6.1, 11.0, 0.55,
             size=15, bold=True, italic=True, color=ED_NAVY)

    add_footer(sld, 3)
    add_notes(sld,
        "The Venn diagram is intentional. Regulation is the context, not the hero. "
        "Our job as PMs is to find the intersection where all three circles overlap. "
        "That intersection is the DPP.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — The Iceberg (HERO)
# ══════════════════════════════════════════════════════════════════════════════
def slide_04():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "FEASIBILITY")
    add_slide_title(sld, "What Everyone Sees vs. What PMs Must Build", y=0.65)
    add_title_rule(sld, y=1.45)

    # Top half — above waterline
    add_rect(sld, 0.5, 1.55, 12.33, 1.65, fill=ED_LGRAY)
    add_text(sld, "THE CONSUMER EXPERIENCE  (10% — visible)",
             0.7, 1.62, 8.0, 0.35, size=11, bold=True, color=ED_GRAY)
    add_text(sld, "10%", 10.8, 1.62, 1.8, 0.85,
             size=52, bold=True, color=ED_GREEN, align=PP_ALIGN.CENTER)
    add_text(sld, "Clean QR code  •  Smartphone UI  •  Product story  •  Sustainability score",
             0.7, 1.98, 9.8, 0.5, size=13, color=ED_BLACK)
    add_text(sld, '"This is what the conference brochure shows"',
             0.7, 2.5, 9.0, 0.35, size=12, italic=True, color=ED_GRAY)

    # Waterline
    add_rect(sld, 0.5, 3.22, 12.33, 0.06, fill=ED_BLUE)
    add_text(sld, "▲ WATERLINE", 0.7, 3.0, 3.0, 0.22,
             size=10, bold=True, color=ED_BLUE)

    # Below waterline — stacked panels
    layers = [
        ("① QR Printing on Packaging",
         "Industrial speed, supplier constraints, label size, ink type, read rates",
         ED_GREEN, 0.18),
        ("② Data Quality in Operations",
         "Who owns the data? How clean is it? Lineage, governance, accountability",
         RGBColor(0x22, 0x60, 0x38), 0.2),
        ("③ Core Data Pipelines",
         "ETL, APIs, real-time vs. batch feeds, latency, schema management",
         ED_BLUE, 0.22),
        ("④ Semantic Data Layers",
         "Ontologies, taxonomy, interoperability across EU systems",
         RGBColor(0x01, 0x4E, 0x7A), 0.22),
        ("⑤ Legal Constraints",
         "GDPR, Green Claims Directive, IP, audit trails, data residency",
         ED_NAVY, 0.24),
    ]
    gy = 3.3
    for name, desc, col, strip_w in layers:
        add_rect(sld, 0.5, gy, 12.33, 0.52, fill=ED_WHITE)
        add_rect(sld, 0.5, gy, strip_w, 0.52, fill=col)
        add_text(sld, name, 0.5 + strip_w + 0.1, gy + 0.04, 5.5, 0.24,
                 size=12, bold=True, color=ED_NAVY)
        add_text(sld, desc, 0.5 + strip_w + 0.1, gy + 0.27, 11.5, 0.22,
                 size=11, color=ED_GRAY)
        gy += 0.54

    add_text(sld, "90%", 10.8, 3.3, 1.8, 2.4,
             size=52, bold=True, color=ED_NAVY, align=PP_ALIGN.CENTER)

    # Bottom quote
    panel_card(sld, 0.5, 6.88 - 0.65, 12.33, 0.55, ED_GREEN, strip_w=0.12)
    add_text(sld, '"The QR code is the tip. The iceberg is your roadmap."',
             0.75, 6.88 - 0.58, 12.0, 0.45,
             size=14, bold=True, italic=True, color=ED_NAVY)

    add_footer(sld, 4)
    add_notes(sld,
        "Pause on the waterline. Everything above is what gets shown in the product brochure. "
        "Everything below is what the PM has to build. "
        "Most DPP projects fail in the layers no one talks about — data quality and semantic interoperability.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Upstream vs Downstream
# ══════════════════════════════════════════════════════════════════════════════
def slide_05():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "FEASIBILITY")
    add_slide_title(sld, "The Currents Below the Surface", y=0.65)
    add_title_rule(sld, y=1.45)

    # Left card — Upstream
    panel_card(sld, 0.5, 1.6, 5.9, 4.5, ED_GREEN, strip_w=0.12)
    add_text(sld, "UPSTREAM", 0.75, 1.7, 5.5, 0.35,
             size=13, bold=True, color=ED_GREEN)
    add_text(sld, "Factory Floor", 0.75, 2.05, 5.5, 0.35,
             size=18, bold=True, color=ED_NAVY)
    bullets_up = [
        "Packaging line speeds: 300–600 units/minute",
        "QR printing: in-house vs. external supplier",
        "Physical constraints: label size, ink type, read rates",
        "Cost per unit changes everything",
    ]
    by = 2.5
    for b in bullets_up:
        add_text(sld, "→  " + b, 0.75, by, 5.5, 0.42,
                 size=13, color=ED_BLACK)
        by += 0.44

    # Center divider
    add_rect(sld, 6.52, 1.6, 0.02, 4.5, fill=ED_LINE)
    add_text(sld, "vs.", 6.22, 3.6, 0.62, 0.5,
             size=14, bold=True, color=ED_GRAY, align=PP_ALIGN.CENTER)

    # Right card — Downstream
    panel_card(sld, 6.7, 1.6, 5.9, 4.5, ED_BLUE, strip_w=0.12)
    add_text(sld, "DOWNSTREAM", 6.95, 1.7, 5.5, 0.35,
             size=13, bold=True, color=ED_BLUE)
    add_text(sld, "Marketing & Web", 6.95, 2.05, 5.5, 0.35,
             size=18, bold=True, color=ED_NAVY)
    bullets_down = [
        "Brand storytelling vs. compliance language",
        "Dynamic content per market / per regulation",
        "1st-party data collection opportunity",
        "Consumer trust is fragile — one bad scan kills it",
    ]
    by = 2.5
    for b in bullets_down:
        add_text(sld, "→  " + b, 6.95, by, 5.5, 0.42,
                 size=13, color=ED_BLACK)
        by += 0.44

    # Wow stat bar
    panel_card(sld, 0.5, 6.2, 12.1, 0.6, ED_NAVY, strip_w=0.12)
    add_text(sld,
             '"The tension between these two worlds is where PMs earn their keep."',
             0.75, 6.28, 11.6, 0.45,
             size=13, bold=True, italic=True, color=ED_NAVY)

    add_footer(sld, 5)
    add_notes(sld,
        "A 1-second delay in QR resolution costs 20% of consumers. "
        "A 6-month data quality delay costs you the product launch. "
        "Upstream and downstream must be co-designed, not handed off sequentially.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — 4 Layers of Granularity
# ══════════════════════════════════════════════════════════════════════════════
def slide_06():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "FEASIBILITY")
    add_slide_title(sld, "Your Core Architecture Decision", y=0.65)
    add_title_rule(sld, y=1.45)

    layers = [
        ("① EAN / GTIN / UPC",
         "Marketing layer — general product info. Lowest complexity, widest reach.",
         "Low", ED_GREEN),
        ("② SKU",
         "Logistics layer — variant & stock management. Enables per-market customisation.",
         "Medium", ED_BLUE),
        ("③ Batch",
         "Mechanical layer — lot recall, quality control. Required for regulatory minimums.",
         "High", ED_NAVY),
        ("④ Serial",
         "Unique item layer — full traceability, resale, authentication. Exponential value.",
         "Exponential", ED_BLACK),
    ]
    ry = 1.58
    for name, desc, badge, col in layers:
        panel_card(sld, 0.5, ry, 10.5, 0.88, col, strip_w=0.14)
        add_text(sld, name, 0.75, ry + 0.08, 5.8, 0.36,
                 size=14, bold=True, color=ED_NAVY)
        add_text(sld, desc, 0.75, ry + 0.45, 9.5, 0.38,
                 size=12, color=ED_GRAY)
        # Badge
        add_rect(sld, 11.1, ry + 0.22, 1.65, 0.38, fill=col)
        add_text(sld, badge, 11.1, ry + 0.23, 1.65, 0.35,
                 size=11, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)
        ry += 0.96

    # Pull quote
    panel_card(sld, 0.5, 5.45, 12.0, 0.68, ED_GREEN, strip_w=0.12)
    add_text(sld,
             '"Moving from GTIN to Serialized changes your entire industrial model — not just your tech stack."',
             0.75, 5.55, 11.5, 0.52,
             size=13, bold=True, italic=True, color=ED_NAVY)

    # Wow stat
    panel_card(sld, 0.5, 6.2, 12.0, 0.62, ED_BLUE, strip_w=0.12)
    add_text(sld,
             "A serialized DPP can double a product's lifetime value via resale & authentication  "
             "(Bain & eBay, 2025) — a £500 garment becomes a £1,000 asset.",
             0.75, 6.28, 11.5, 0.5,
             size=12, color=ED_BLACK)

    add_footer(sld, 6)
    add_notes(sld,
        "Each level is a strategic decision, not a technical one. "
        "Serial level requires a complete rethink of your industrial model. "
        "Ask the audience: 'Which level are you at today?'")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — OPEX vs CAPEX Matrix
# ══════════════════════════════════════════════════════════════════════════════
def slide_07():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "FEASIBILITY")
    add_slide_title(sld, "Everything Is Possible. Nothing Is Free.", y=0.65)
    add_title_rule(sld, y=1.45)

    # 2×2 grid on left
    gx, gy = 0.5, 1.6
    cw, ch = 3.1, 1.9
    # Axis labels
    add_text(sld, "CAPEX Investment →", gx + 0.5, gy - 0.38, 6.0, 0.3,
             size=11, bold=True, color=ED_GRAY)
    add_text(sld, "Low", gx + 0.5, gy - 0.18, 2.5, 0.22, size=10, color=ED_GRAY)
    add_text(sld, "High", gx + 0.5 + cw, gy - 0.18, 2.5, 0.22, size=10, color=ED_GRAY)

    cells = [
        # (row, col, header_fill, title, desc)
        (0, 0, ED_LGRAY, "External\nSerialisation", "High OPEX, Low CAPEX\nFast to market"),
        (0, 1, ED_LGRAY, "Hybrid Model", "High OPEX + High CAPEX\nMax flexibility"),
        (1, 0, ED_LGRAY, "Static QR\n(GTIN only)", "Low cost, low value\nCompliance-minimum"),
        (1, 1, ED_LGRAY, "In-factory\nBatch/Serial", "High CAPEX, Low OPEX\nat scale"),
    ]
    opex_labels = ["HIGH OPEX", "LOW OPEX"]
    for row in range(2):
        # OPEX label
        add_text(sld, opex_labels[row],
                 gx - 0.02, gy + row * ch + ch / 2 - 0.2, 0.45, 0.4,
                 size=9, bold=True, color=ED_GRAY)
        for col in range(2):
            cx = gx + col * cw
            cy = gy + row * ch
            # Header cell
            hcol = ED_NAVY if (row == 0 and col == 1) or (row == 1 and col == 0) else ED_LGRAY
            add_rect(sld, cx, cy, cw, 0.45, fill=hcol, line_color=ED_LINE, line_width=0.75)
            r = [c for c in cells if c[0] == row and c[1] == col][0]
            tcol = ED_WHITE if hcol == ED_NAVY else ED_NAVY
            add_text(sld, r[3], cx + 0.1, cy + 0.05, cw - 0.2, 0.38,
                     size=12, bold=True, color=tcol, align=PP_ALIGN.CENTER)
            add_rect(sld, cx, cy + 0.45, cw, ch - 0.45, fill=ED_LGRAY, line_color=ED_LINE, line_width=0.75)
            add_text(sld, r[4], cx + 0.12, cy + 0.52, cw - 0.24, ch - 0.62,
                     size=11, color=ED_GRAY, align=PP_ALIGN.CENTER)

    # Decision triggers on right
    triggers = [
        ("Volume > 10M units/year", "→  Evaluate CAPEX", ED_GREEN),
        ("Time to market < 18 months", "→  Lean OPEX", ED_BLUE),
        ("Recall risk high", "→  Minimum Batch level", ED_NAVY),
        ("Resale / auth use case", "→  Serial is the only answer", ED_BLACK),
    ]
    rx = 6.85
    ry = 1.6
    add_text(sld, "DECISION TRIGGERS", rx, ry - 0.35, 5.8, 0.3,
             size=11, bold=True, color=ED_GRAY)
    for trig, action, col in triggers:
        panel_card(sld, rx, ry, 5.9, 0.82, col, strip_w=0.12)
        add_text(sld, trig,  rx + 0.25, ry + 0.08, 5.5, 0.32, size=12, bold=True, color=ED_NAVY)
        add_text(sld, action, rx + 0.25, ry + 0.42, 5.5, 0.32, size=12, color=col)
        ry += 0.92

    # Bottom callout
    panel_card(sld, 0.5, 5.95, 12.0, 0.75, ED_NAVY, strip_w=0.12)
    add_text(sld,
             '"The right answer depends on your volume, your timeline, '
             'and your ambition — not your tech team\'s preference."',
             0.75, 6.05, 11.5, 0.58,
             size=13, bold=True, italic=True, color=ED_NAVY)

    add_footer(sld, 7)
    add_notes(sld,
        "Walk through each quadrant. The Static QR (GTIN only) is the compliance minimum — "
        "it satisfies the regulator but creates zero value. "
        "The Serial in-factory model is the endgame for brands with scale and resale ambitions.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Why Consumers Care
# ══════════════════════════════════════════════════════════════════════════════
def slide_08():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "VIABILITY")
    add_slide_title(sld, "The Business Case Is Already There", y=0.65)
    add_title_rule(sld, y=1.45)

    stats = [
        ("87%", "of consumers expect detailed supply chain info", "NielsenIQ 2024", ED_BLUE),
        ("56%", "say authentication is the #1 DPP feature they want", "Certilogo 2024", ED_NAVY),
        ("71%", "say DPP adoption would increase their brand trust", "Cirpass-2 2024", ED_GREEN),
        ("2×", "product lifetime value via DPP-enabled resale", "Bain & eBay 2025", ED_BLUE),
        ("1st", "scan converts anonymous buyer → known advocate", "L'Oréal internal", ED_NAVY),
    ]
    sx = 0.5
    for stat, lbl, src, col in stats:
        add_rect(sld, sx, 1.6, 2.38, 3.8, fill=ED_LGRAY)
        add_rect(sld, sx, 1.6, 2.38, 0.1, fill=col)
        add_text(sld, stat, sx + 0.1, 1.78, 2.18, 1.1,
                 size=42, bold=True, color=col, align=PP_ALIGN.CENTER)
        add_text(sld, lbl,  sx + 0.1, 2.9, 2.18, 1.2,
                 size=11, color=ED_BLACK, align=PP_ALIGN.CENTER)
        add_text(sld, src,  sx + 0.1, 4.15, 2.18, 0.35,
                 size=10, italic=True, color=ED_GRAY, align=PP_ALIGN.CENTER)
        sx += 2.48

    # Headline panel
    add_rect(sld, 0.5, 5.62, 12.0, 0.98, fill=ED_NAVY)
    add_text(sld,
             '"DPP is not a cost center. It is a customer acquisition and retention engine."',
             0.75, 5.75, 11.5, 0.75,
             size=16, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)

    add_footer(sld, 8)
    add_notes(sld,
        "Each stat answers a different stakeholder. "
        "87% is for your CMO. 56% is for your product team. "
        "71% is for your CFO building the business case. "
        "The 1st-party CRM angle is the one that usually surprises the room.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — GS1 Standard
# ══════════════════════════════════════════════════════════════════════════════
def slide_09():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "VIABILITY")
    add_slide_title(sld, "The 50-Year-Old Barcode Is Dead. Long Live the Digital Link.", y=0.55)
    add_title_rule(sld, y=1.35)

    # Left panel — old barcode
    panel_card(sld, 0.5, 1.5, 5.5, 4.3, ED_GRAY, strip_w=0.12)
    add_text(sld, "OLD BARCODE  ✗", 0.75, 1.62, 5.0, 0.38,
             size=13, bold=True, color=ED_GRAY)
    # Barcode lines simulation
    bx = 0.75
    for i in range(28):
        w = 0.045 if i % 3 != 0 else 0.02
        add_rect(sld, bx, 2.05, w, 1.0, fill=ED_BLACK)
        bx += 0.065 + (0.02 if i % 2 == 0 else 0)
    bullets_old = [
        "✗  Price only — no product story",
        "✗  No consumer engagement",
        "✗  Static, never updatable",
        "✗  No traceability data",
    ]
    by = 3.18
    for b in bullets_old:
        add_text(sld, b, 0.75, by, 5.0, 0.42, size=13, color=ED_GRAY)
        by += 0.44

    # Arrow
    add_text(sld, "→", 6.15, 3.1, 0.9, 0.6,
             size=36, bold=True, color=ED_BLUE, align=PP_ALIGN.CENTER)

    # Right panel — GS1 Digital Link QR
    panel_card(sld, 7.15, 1.5, 5.6, 4.3, ED_GREEN, strip_w=0.12)
    add_text(sld, "GS1 DIGITAL LINK  ✓", 7.4, 1.62, 5.1, 0.38,
             size=13, bold=True, color=ED_GREEN)
    # QR mockup (simple grid)
    qx, qy = 7.4, 2.05
    cell = 0.085
    pattern = [
        [1,1,1,1,1,1,1,0,1,0,1,1,1,1,1,1,1],
        [1,0,0,0,0,0,1,0,0,1,1,0,0,0,0,0,1],
        [1,0,1,1,1,0,1,0,1,0,1,0,1,1,1,0,1],
        [1,0,1,1,1,0,1,0,0,1,1,0,1,1,1,0,1],
        [1,0,1,1,1,0,1,0,1,0,1,0,1,1,1,0,1],
        [1,0,0,0,0,0,1,0,0,0,1,0,0,0,0,0,1],
        [1,1,1,1,1,1,1,0,1,0,1,1,1,1,1,1,1],
        [0,0,0,0,0,0,0,0,1,0,0,0,0,0,0,0,0],
        [1,0,1,1,0,1,1,0,1,0,1,1,0,0,1,0,1],
        [0,1,0,0,1,0,0,0,0,1,1,0,1,1,0,1,0],
        [1,1,1,1,1,1,1,0,1,0,1,0,1,0,1,1,1],
    ]
    for ri, row in enumerate(pattern):
        for ci, val in enumerate(row):
            if val:
                add_rect(sld, qx + ci * cell, qy + ri * cell, cell, cell, fill=ED_NAVY)

    bullets_new = [
        "✓  No app required — native camera scan",
        "✓  Interoperable across all EU systems",
        "✓  One code → infinite digital destinations",
        "✓  Packaging becomes a permanent channel",
    ]
    by = 3.18
    for b in bullets_new:
        add_text(sld, b, 7.4, by, 5.1, 0.42, size=13, color=ED_BLACK)
        by += 0.44

    # Bottom wow quote
    panel_card(sld, 0.5, 5.9, 12.0, 0.78, ED_BLUE, strip_w=0.12)
    add_text(sld,
             '"The GS1 Digital Link is not a QR code. It is a URL embedded in a QR code. '
             'The product page never expires. You can update it without touching the packaging."',
             0.75, 5.99, 11.5, 0.62,
             size=12, italic=True, color=ED_NAVY)

    add_footer(sld, 9)
    add_notes(sld,
        "This is the moment to show the GS1 Digital Link on your phone if you have it. "
        "The standard already exists. The infrastructure already exists. "
        "The GS1 Digital Link is backward compatible — at checkout it reads price, on a phone it reads everything.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — EBS Consortium / Trust
# ══════════════════════════════════════════════════════════════════════════════
def slide_10():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "VIABILITY")
    add_slide_title(sld, "Why Third-Party Validation Is Non-Negotiable", y=0.65)
    add_title_rule(sld, y=1.45)

    # Big stat headline
    add_text(sld, "73%", 0.7, 1.6, 3.0, 1.1,
             size=72, bold=True, color=ED_NAVY)
    add_text(sld,
             "of consumers distrust brand-owned\nsustainability claims\n(Edelman Trust Barometer)",
             3.75, 1.75, 5.0, 1.0,
             size=14, color=ED_GRAY)

    # 3 columns
    cols_data = [
        ("WITHOUT EBS", [
            "Fragmented claims",
            "Greenwashing risk",
            "Regulatory exposure",
            "Consumer scepticism",
        ], ED_RED),
        ("WITH EBS", [
            "Harmonized A–E score",
            "Automated & auditable",
            "Science-based methodology",
            "EU-aligned framework",
        ], ED_GREEN),
        ("RESULT", [
            "Brand equity preserved",
            "Regulatory compliance",
            "One trusted system",
            "Competitive advantage",
        ], ED_BLUE),
    ]
    cx = 0.5
    for title, bullets, col in cols_data:
        panel_card(sld, cx, 2.9, 3.95, 3.0, col, strip_w=0.14)
        add_text(sld, title, cx + 0.25, 3.0, 3.5, 0.35,
                 size=12, bold=True, color=col)
        by = 3.42
        for b in bullets:
            add_text(sld, "•  " + b, cx + 0.25, by, 3.6, 0.38, size=12, color=ED_BLACK)
            by += 0.42
        cx += 4.1

    # EBS description
    panel_card(sld, 0.5, 6.0, 12.0, 0.72, ED_NAVY, strip_w=0.12)
    add_text(sld,
             "The EcoBeautyScore Consortium: industry-wide, science-based, EU-aligned. "
             "Independent methodology = credibility that marketing cannot manufacture.",
             0.75, 6.1, 11.5, 0.55,
             size=13, color=ED_BLACK)

    add_footer(sld, 10)
    add_notes(sld,
        "73% distrust is the number that changes the conversation. "
        "Marketing claims are not credible without third-party validation. "
        "EBS gives you the methodology + the A-E score + the QR on packaging. "
        "It's a system, not a badge.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — EBS at L'Oréal
# ══════════════════════════════════════════════════════════════════════════════
def slide_11():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "VIABILITY — CASE STUDY")
    add_slide_title(sld, "What Industrial-Scale DPP Actually Looks Like", y=0.65)
    add_title_rule(sld, y=1.45)

    # Timeline
    add_rect(sld, 0.7, 1.85, 11.8, 0.08, fill=ED_LINE)
    milestones = [
        (0.7,  "2013", "Sustainability\nambition set",   ED_GREEN),
        (3.65, "2017", "SPOT ecodesign\ntool live",      ED_BLUE),
        (6.15, "2020", "PIL score live;\nEBS Consortium created", ED_GREEN),
        (8.75, "2021", "EBS goes live\nA–E scoring",     ED_BLUE),
        (11.4, "Now",  "Global rollout\nunderway",       ED_NAVY),
    ]
    for mx, yr, lbl, col in milestones:
        add_rect(sld, mx - 0.08, 1.78, 0.16, 0.24, fill=col)
        add_text(sld, yr,  mx - 0.45, 2.05, 0.9, 0.25,
                 size=11, bold=True, color=col, align=PP_ALIGN.CENTER)
        add_text(sld, lbl, mx - 0.55, 2.32, 1.1, 0.5,
                 size=10, color=ED_GRAY, align=PP_ALIGN.CENTER)

    # A–E scoring cards
    grades = [
        ("A", RGBColor(0x27, 0x80, 0x4F)),
        ("B", RGBColor(0x5A, 0xA0, 0x4A)),
        ("C", RGBColor(0xF5, 0xC5, 0x18)),
        ("D", RGBColor(0xF0, 0x87, 0x34)),
        ("E", RGBColor(0xC0, 0x39, 0x2B)),
    ]
    gx = 0.7
    add_text(sld, "EcoBeautyScore A–E Grading System", 0.7, 3.0, 6.0, 0.32,
             size=12, bold=True, color=ED_GRAY)
    for letter, col in grades:
        add_rect(sld, gx, 3.35, 2.2, 1.1, fill=col)
        add_text(sld, letter, gx, 3.4, 2.2, 0.95,
                 size=44, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)
        gx += 2.3

    # Scale stats
    stats_r = [
        ("Entire L'Oréal portfolio", "Products scored"),
        ("Garnier France", "Live QR case"),
        ("Global", "Coverage"),
    ]
    rx = 7.5
    add_text(sld, "SCALE ACHIEVED", 7.5, 3.0, 5.5, 0.32, size=12, bold=True, color=ED_GRAY)
    for val, lbl in stats_r:
        add_rect(sld, rx, 3.35, 5.5, 0.92, fill=ED_LGRAY)
        add_rect(sld, rx, 3.35, 0.12, 0.92, fill=ED_GREEN)
        add_text(sld, val, rx + 0.25, 3.42, 5.1, 0.4, size=14, bold=True, color=ED_NAVY)
        add_text(sld, lbl, rx + 0.25, 3.82, 5.1, 0.32, size=11, color=ED_GRAY)
        rx = 0   # only one column on right, stack... let's fix
        # Actually let me redo this as vertical stacking
        break

    # Redo right stats as vertical stack
    rdata = [
        ("Entire L'Oréal portfolio", "Products scored", ED_GREEN),
        ("Garnier France (live)", "QR on packaging", ED_BLUE),
        ("Global coverage", "Deployed at scale", ED_NAVY),
    ]
    ry = 3.35
    for val, lbl, col in rdata:
        panel_card(sld, 7.5, ry, 5.4, 0.82, col, strip_w=0.12)
        add_text(sld, val, 7.75, ry + 0.08, 4.9, 0.35, size=13, bold=True, color=ED_NAVY)
        add_text(sld, lbl, 7.75, ry + 0.45, 4.9, 0.28, size=11, color=ED_GRAY)
        ry += 0.9

    # Quote
    panel_card(sld, 0.7, 5.62, 11.8, 0.78, ED_GREEN, strip_w=0.12)
    add_text(sld,
             '"We didn\'t wait for the regulation. We moved first — '
             'and it gave us 3 years of learning before our competitors were even in the room."',
             0.95, 5.72, 11.3, 0.62,
             size=13, italic=True, color=ED_NAVY)

    add_footer(sld, 11)
    add_notes(sld,
        "The L'Oréal timeline is the proof of concept. "
        "Eight years from ambition to live QR on packaging at global scale. "
        "EBS launched in 2021 — before the regulation was written. "
        "That's what first-mover advantage looks like in practice.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Brand Language
# ══════════════════════════════════════════════════════════════════════════════
def slide_12():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "DESIRABILITY")
    add_slide_title(sld, "One Backbone. Infinite Brand Expressions.", y=0.65)
    add_title_rule(sld, y=1.45)

    # Phone mockup — La Roche-Posay
    add_rect(sld, 0.5, 1.6, 3.0, 4.3, fill=ED_LGRAY, line_color=ED_LINE, line_width=1)
    add_rect(sld, 0.5, 1.6, 3.0, 0.32, fill=ED_NAVY)
    add_text(sld, "La Roche-Posay", 0.6, 1.63, 2.8, 0.28,
             size=11, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)
    lrp_lines = [
        ("CLINICAL FORMULA", 10, True, ED_NAVY),
        ("Toleriane Hydrating\nGentle Cleanser", 12, True, ED_NAVY),
        ("", 8, False, ED_GRAY),
        ("Ingredients verified\nby dermatologists", 10, False, ED_GRAY),
        ("Recyclability: A", 11, True, ED_GREEN),
        ("Scan to learn more →", 10, False, ED_BLUE),
    ]
    ly = 2.05
    for txt, sz, bd, col in lrp_lines:
        if txt:
            add_text(sld, txt, 0.65, ly, 2.7, 0.45, size=sz, bold=bd, color=col, align=PP_ALIGN.CENTER)
        ly += 0.48 if txt else 0.18

    # Phone mockup — Garnier
    add_rect(sld, 3.85, 1.6, 3.0, 4.3, fill=ED_LGRAY, line_color=ED_LINE, line_width=1)
    add_rect(sld, 3.85, 1.6, 3.0, 0.32, fill=ED_GREEN)
    add_text(sld, "Garnier", 3.95, 1.63, 2.8, 0.28,
             size=11, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)
    garnier_lines = [
        ("NATURAL ORIGIN", 10, True, ED_GREEN),
        ("Aloe Vera\nMicellar Water", 12, True, ED_NAVY),
        ("", 8, False, ED_GRAY),
        ("96% natural origin\ningredients", 10, False, ED_GRAY),
        ("Eco-score: B", 11, True, ED_BLUE),
        ("How to recycle →", 10, False, ED_GREEN),
    ]
    ly = 2.05
    for txt, sz, bd, col in garnier_lines:
        if txt:
            add_text(sld, txt, 3.95, ly, 2.7, 0.45, size=sz, bold=bd, color=col, align=PP_ALIGN.CENTER)
        ly += 0.48 if txt else 0.18

    # PM insight
    panel_card(sld, 0.5, 6.0, 6.4, 0.72, ED_NAVY, strip_w=0.12)
    add_text(sld,
             '"Same data. Same regulation. The experience must feel like the brand."',
             0.75, 6.1, 6.0, 0.55,
             size=12, italic=True, color=ED_NAVY)

    # 3 design principles on right
    principles = [
        ("Compliance Layer", "Standardised, auditable, interoperable", ED_NAVY),
        ("Brand Layer", "Visual DNA, tone of voice, content strategy", ED_GREEN),
        ("Engagement Layer", "Dynamic, contextual, personalised", ED_BLUE),
    ]
    ry = 1.6
    for title, desc, col in principles:
        panel_card(sld, 7.1, ry, 5.9, 1.3, col, strip_w=0.12)
        add_text(sld, title, 7.35, ry + 0.1, 5.5, 0.38, size=13, bold=True, color=ED_NAVY)
        add_text(sld, desc,  7.35, ry + 0.5, 5.5, 0.65, size=12, color=ED_GRAY)
        ry += 1.42

    add_footer(sld, 12)
    add_notes(sld,
        "La Roche-Posay is clinical, cold, scientific. Garnier is warm, earthy, natural. "
        "The DPP data underneath is identical — same GTIN, same EBS score. "
        "The PM's job is to ensure the compliance layer never bleeds into the brand layer.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 13 — Immersive Experiences
# ══════════════════════════════════════════════════════════════════════════════
def slide_13():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "DESIRABILITY")
    add_slide_title(sld, "From Information to Experience", y=0.65)
    add_title_rule(sld, y=1.45)

    # 4 cards in 2×2 grid
    cards = [
        ("Virtual Try-On (VTO)",
         "Scan → see the lipstick shade on your face in real time", ED_GREEN),
        ("Hair Diagnostic",
         "Scan → personalized hair care routine based on your exact SKU", ED_BLUE),
        ("How to Use",
         "Scan → tutorial video linked to the exact product variant you bought", ED_NAVY),
        ("How to Recycle",
         "Scan → geolocated recycling instructions for your city, right now", ED_GREEN),
    ]
    positions = [
        (0.5, 1.6),
        (6.7, 1.6),
        (0.5, 3.95),
        (6.7, 3.95),
    ]
    strips = [ED_GREEN, ED_BLUE, ED_NAVY, ED_GREEN]
    for i, (card, pos, strip) in enumerate(zip(cards, positions, strips)):
        title, desc, col = card
        px, py = pos
        panel_card(sld, px, py, 5.95, 2.1, strip, strip_w=0.14)
        add_text(sld, title, px + 0.25, py + 0.12, 5.55, 0.45,
                 size=15, bold=True, color=ED_NAVY)
        add_text(sld, desc,  px + 0.25, py + 0.6,  5.55, 1.35,
                 size=13, color=ED_BLACK)

    # Bottom callout bar
    add_rect(sld, 0.5, 6.18, 12.0, 0.55, fill=ED_NAVY)
    add_text(sld,
             '"We turned a compliance QR code into a loyalty mechanic. '
             'Every scan is a brand touchpoint we now own."  '
             '— ~4% session exposure already generating measurable uplift (L\'Oréal internal)',
             0.75, 6.25, 11.5, 0.42,
             size=12, color=ED_WHITE)

    add_footer(sld, 13)
    add_notes(sld,
        "These four use cases show the progression from compliance to commerce. "
        "VTO and Hair Diagnostic are loyalty mechanics. "
        "How to Use reduces returns. How to Recycle addresses ESG commitments. "
        "The same QR code enables all four with zero additional packaging cost.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 14 — Placebo Method
# ══════════════════════════════════════════════════════════════════════════════
def slide_14():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "METHOD")
    add_slide_title(sld, "You Don't Need a Full DPP to Learn Everything About One", y=0.65)
    add_title_rule(sld, y=1.45)

    # Left panel — Placebo
    panel_card(sld, 0.5, 1.6, 5.5, 4.55, ED_GRAY, strip_w=0.14)
    add_text(sld, "STAGE 1 — PLACEBO PILOT", 0.75, 1.72, 5.1, 0.38,
             size=12, bold=True, color=ED_GRAY)
    add_text(sld, "Test the hypothesis\nbefore the infrastructure", 0.75, 2.15, 5.1, 0.65,
             size=16, bold=True, color=ED_NAVY)
    placebo_pts = [
        "A sticker QR on a prototype box",
        "Linked to a lightweight landing page",
        "Measure: scan rate, dwell time, intent signals",
        "Zero CAPEX — validate before you build",
    ]
    by = 2.9
    for pt in placebo_pts:
        add_text(sld, "→  " + pt, 0.75, by, 5.1, 0.42, size=13, color=ED_BLACK)
        by += 0.44

    # Arrow
    add_text(sld, "→", 6.12, 3.45, 0.85, 0.7,
             size=40, bold=True, color=ED_BLUE, align=PP_ALIGN.CENTER)

    # Right panel — Industrial
    panel_card(sld, 7.1, 1.6, 5.6, 4.55, ED_GREEN, strip_w=0.14)
    add_text(sld, "STAGE 2 — INDUSTRIAL SCALE", 7.35, 1.72, 5.1, 0.38,
             size=12, bold=True, color=ED_GREEN)
    add_text(sld, "Commit to the model\nonly once the data says yes", 7.35, 2.15, 5.1, 0.65,
             size=16, bold=True, color=ED_NAVY)
    indust_pts = [
        "Serialized QR on live packaging line",
        "Connected to full data pipeline",
        "Regulatory-grade audit trail",
        "Consumer-grade brand experience",
    ]
    by = 2.9
    for pt in indust_pts:
        add_text(sld, "→  " + pt, 7.35, by, 5.1, 0.42, size=13, color=ED_BLACK)
        by += 0.44

    # Bottom quote
    panel_card(sld, 0.5, 6.22, 12.0, 0.6, ED_GREEN, strip_w=0.12)
    add_text(sld,
             '"We tested the consumer hypothesis with a sticker and a landing page. '
             'We validated the business case before spending a single euro on industrial integration."',
             0.75, 6.3, 11.5, 0.48,
             size=12, italic=True, color=ED_NAVY)

    add_footer(sld, 14)
    add_notes(sld,
        "The Placebo method is the PM's secret weapon. "
        "Ship a lightweight test before committing to infrastructure. "
        "Measure consumer behaviour with zero CAPEX. "
        "Use data to justify — or kill — the business case before the tech build.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 15 — Key Takeaways
# ══════════════════════════════════════════════════════════════════════════════
def slide_15():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)
    add_category(sld, "CONCLUSION")
    add_slide_title(sld, "What to Take Back to Your Team Tomorrow", y=0.65)
    add_title_rule(sld, y=1.45)

    takeaways = [
        ("01", ED_GREEN, "Know Your Iceberg Depth",
         "GTIN → SKU → Batch → Serial. Each level is a strategic decision, not a technical one. "
         "Align with your volume, your timeline, your ambition."),
        ("02", ED_BLUE,  "Build for Standards, Not for One Regulation",
         "GS1 Digital Link + EBS Consortium = interoperable, future-proof, trusted. "
         "Don't build proprietary — build connected."),
        ("03", ED_NAVY, "Test First. Scale Fast. Delight Always.",
         "The Placebo method works. Start with the consumer hypothesis. "
         "Validate with data. Then — and only then — commit to the industrial model."),
    ]
    ry = 1.6
    for num, col, title, desc in takeaways:
        panel_card(sld, 0.5, ry, 12.0, 1.38, col, strip_w=0.14)
        add_text(sld, num,   0.8,  ry + 0.3, 0.85, 0.75,
                 size=32, bold=True, color=col)
        add_text(sld, title, 1.75, ry + 0.1, 10.5, 0.45,
                 size=16, bold=True, color=ED_NAVY)
        add_text(sld, desc,  1.75, ry + 0.58, 10.5, 0.72,
                 size=13, color=ED_BLACK)
        ry += 1.5

    # Closing stat — full width navy bar
    add_rect(sld, 0.5, 6.05, 12.0, 0.73, fill=ED_NAVY)
    add_text(sld,
             '"46% of brands have no DPP plan. '
             'The early movers are writing the rules. Which side of that number are you on?"',
             0.75, 6.13, 11.5, 0.58,
             size=14, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)

    add_footer(sld, 15)
    add_notes(sld,
        "Bring it back to the framework: Feasibility, Viability, Desirability. "
        "Each takeaway maps to one dimension. "
        "End with the question — pause after 'which side of that number are you on?' "
        "Let the silence do the work.")

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 16 — Q&A / Thank You
# ══════════════════════════════════════════════════════════════════════════════
def slide_16():
    sld = prs.slides.add_slide(BLANK)
    add_bg(sld)

    # Large headline
    add_text(sld, "Let's Talk DPP", 0.7, 0.85, 9.0, 0.9,
             size=48, bold=True, color=ED_NAVY)
    add_text(sld, "Digital Product Passports as Strategic Infrastructure",
             0.7, 1.82, 10.0, 0.45,
             size=18, italic=True, color=ED_GREEN)

    # Panel info box
    panel_card(sld, 0.7, 2.42, 11.6, 0.88, ED_BLUE, strip_w=0.12)
    add_text(sld,
             "Panel: \"Digital Product Passports as Strategic Infrastructure\"",
             0.95, 2.52, 11.1, 0.32, size=13, bold=True, color=ED_NAVY)
    add_text(sld,
             "March 26th  •  16:20–17:00 CET  •  Moderator: Roxy Swails",
             0.95, 2.84, 11.1, 0.32, size=12, color=ED_GRAY)

    add_title_rule(sld, y=3.42)

    # 3 conversation starters
    starters = [
        "What's your current granularity level — GTIN, SKU, Batch, or Serial?",
        "Where's your biggest iceberg layer — upstream printing or downstream data quality?",
        "Have you run a Placebo test yet?",
    ]
    add_text(sld, "CONVERSATION STARTERS", 0.7, 3.52, 8.0, 0.3,
             size=11, bold=True, color=ED_GRAY)
    sy = 3.88
    for starter in starters:
        add_rect(sld, 0.7, sy, 11.6, 0.68, fill=ED_LGRAY)
        add_rect(sld, 0.7, sy, 0.1, 0.68, fill=ED_BLUE)
        add_text(sld, "→  " + starter, 0.92, sy + 0.13, 11.15, 0.42,
                 size=13, color=ED_BLACK)
        sy += 0.78

    # Bottom bar
    add_rect(sld, 0, 6.85, SW, 0.5, fill=ED_GREEN)
    add_text(sld, "Thank you  —  gal.marom@loreal.com  |  linkedin.com/in/galmarom",
             0.5, 6.9, 12.0, 0.38,
             size=13, bold=True, color=ED_WHITE, align=PP_ALIGN.CENTER)

    add_footer(sld, 16)
    add_notes(sld,
        "Leave the three questions on screen during Q&A. "
        "They are designed to start real conversations, not panel theatre. "
        "If time allows, invite the audience to answer question 1 by show of hands.")

# ── Build all slides ───────────────────────────────────────────────────────────
slide_01()
slide_02()
slide_03()
slide_04()
slide_05()
slide_06()
slide_07()
slide_08()
slide_09()
slide_10()
slide_11()
slide_12()
slide_13()
slide_14()
slide_15()
slide_16()

# ── Save ───────────────────────────────────────────────────────────────────────
OUTPUT = "/Users/galmarom/claude/DPP-conference/DPP-Berlin-Editorial.pptx"
prs.save(OUTPUT)
print(f"Saved: {OUTPUT}")
print(f"Slides: {len(prs.slides)}")
