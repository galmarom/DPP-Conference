#!/usr/bin/env python3
"""
DPP Berlin Conference — CONSULTING STYLE PowerPoint Generator
McKinsey/BCG strategy consulting aesthetic
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Color palette ──────────────────────────────────────────────────────────────
CS_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
CS_NAVY   = RGBColor(0x0D, 0x20, 0x40)
CS_BLUE   = RGBColor(0x24, 0x47, 0x7F)
CS_LBLUE  = RGBColor(0xE8, 0xEF, 0xF8)
CS_RED    = RGBColor(0xC0, 0x39, 0x2B)
CS_GRAY   = RGBColor(0x8C, 0x9B, 0xAB)
CS_LGRAY  = RGBColor(0xF4, 0xF6, 0xF8)
CS_BORDER = RGBColor(0xCB, 0xD5, 0xE0)
CS_GREEN  = RGBColor(0x1A, 0x6B, 0x3A)

# ── Slide dimensions ───────────────────────────────────────────────────────────
W = Inches(13.33)
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H
BLANK = prs.slide_layouts[6]


# ══════════════════════════════════════════════════════════════════════════════
# Helper functions
# ══════════════════════════════════════════════════════════════════════════════

def add_slide():
    return prs.slides.add_slide(BLANK)


def rect(slide, x, y, w, h, fill, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(1, x, y, w, h)  # MSO_SHAPE_TYPE.RECTANGLE = 1
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line_color:
        shape.line.color.rgb = line_color
        if line_width:
            shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def txbox(slide, x, y, w, h, text, size, color, bold=False, italic=False,
          align=PP_ALIGN.LEFT, wrap=True, spacing_after=0):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    if spacing_after:
        p.space_after = Pt(spacing_after)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    return tb


def multiline_txbox(slide, x, y, w, h, lines, default_size, default_color,
                    default_bold=False, align=PP_ALIGN.LEFT, spacing=4):
    """lines = list of dicts: {text, size, color, bold, italic}"""
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for line in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(spacing)
        run = p.add_run()
        run.text = line.get("text", "")
        run.font.size = Pt(line.get("size", default_size))
        run.font.color.rgb = line.get("color", default_color)
        run.font.bold = line.get("bold", default_bold)
        run.font.italic = line.get("italic", False)
    return tb


def top_bar(slide):
    """CS_BLUE 8pt bar at very top, full width — on every content slide."""
    rect(slide, 0, 0, W, Pt(8), CS_BLUE)


def divider(slide, y=Inches(1.3)):
    """1pt CS_BORDER horizontal divider below title area."""
    rect(slide, Inches(0.35), y, Inches(12.63), Pt(1), CS_BORDER)


def slide_number(slide, n):
    txbox(slide, Inches(12.5), Inches(7.1), Inches(0.6), Inches(0.25),
          str(n), 10, CS_GRAY, align=PP_ALIGN.RIGHT)


def footer_bar(slide):
    """Thin footer area — CS_BORDER top line."""
    rect(slide, 0, Inches(7.05), W, Pt(1), CS_BORDER)


def takeaway(slide, text):
    """Full-width takeaway box at bottom of content slides."""
    bx = Inches(0.35)
    by = Inches(6.55)
    bw = Inches(12.63)
    bh = Inches(0.65)
    # background panel
    rect(slide, bx, by, bw, bh, CS_LGRAY)
    # left blue strip
    rect(slide, bx, by, Pt(6), bh, CS_BLUE)
    # text
    tb = slide.shapes.add_textbox(bx + Pt(12), by, bw - Pt(18), bh)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r1 = p.add_run()
    r1.text = "Key insight:  "
    r1.font.size = Pt(12)
    r1.font.bold = True
    r1.font.color.rgb = CS_NAVY
    r2 = p.add_run()
    r2.text = text
    r2.font.size = Pt(12)
    r2.font.bold = False
    r2.font.color.rgb = CS_NAVY


def action_title(slide, title, subtitle=""):
    txbox(slide, Inches(0.35), Inches(0.18), Inches(12.63), Inches(0.7),
          title, 28, CS_NAVY, bold=True)
    if subtitle:
        txbox(slide, Inches(0.35), Inches(0.85), Inches(12.63), Inches(0.35),
              subtitle, 13, CS_GRAY, italic=True)


def finding_row(slide, x, y, w, h, number, title, body, num_color=None):
    """Numbered finding row: number | title + body."""
    if num_color is None:
        num_color = CS_BLUE
    # background
    rect(slide, x, y, w, h, CS_LGRAY)
    # number
    txbox(slide, x + Inches(0.1), y + Inches(0.03), Inches(0.5), h,
          number, 18, num_color, bold=True, align=PP_ALIGN.CENTER)
    # title + body
    tb = slide.shapes.add_textbox(x + Inches(0.65), y + Inches(0.04),
                                  w - Inches(0.75), h - Inches(0.08))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = CS_NAVY
    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = body
    r2.font.size = Pt(11)
    r2.font.color.rgb = CS_GRAY


def stat_box(slide, x, y, w, h, number, label, source=""):
    rect(slide, x, y, w, h, CS_LGRAY)
    txbox(slide, x, y + Inches(0.08), w, Inches(0.55),
          number, 34, CS_BLUE, bold=True, align=PP_ALIGN.CENTER)
    txbox(slide, x, y + Inches(0.58), w, Inches(0.35),
          label, 11, CS_GRAY, align=PP_ALIGN.CENTER)
    if source:
        txbox(slide, x, y + Inches(0.88), w, Inches(0.2),
              source, 9, CS_GRAY, italic=True, align=PP_ALIGN.CENTER)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════════
def slide_01():
    sl = add_slide()
    # Full CS_NAVY background
    rect(sl, 0, 0, W, H, CS_NAVY)
    # Top bar CS_BLUE
    rect(sl, 0, 0, W, Pt(8), CS_BLUE)
    # Left accent strip CS_BLUE
    rect(sl, 0, 0, Inches(0.4), H, CS_BLUE)

    # Main title
    txbox(sl, Inches(0.65), Inches(1.3), Inches(9.5), Inches(2.0),
          "Digital Product Passport\nfor Product Managers",
          40, CS_WHITE, bold=True)

    # Subtitle
    txbox(sl, Inches(0.65), Inches(3.25), Inches(9.0), Inches(0.5),
          "Turning Compliance into Customer Value",
          18, CS_LBLUE, italic=True)

    # Horizontal divider below subtitle
    rect(sl, Inches(0.65), Inches(3.85), Inches(5.5), Pt(2), CS_BLUE)

    # Wow stat panel
    wp = rect(sl, Inches(0.65), Inches(4.1), Inches(9.0), Inches(1.4), CS_LBLUE)
    txbox(sl, Inches(0.85), Inches(4.2), Inches(8.6), Inches(0.45),
          "62.5 billion passports by 2030",
          34, CS_BLUE, bold=True)
    txbox(sl, Inches(0.85), Inches(4.62), Inches(8.6), Inches(0.35),
          "Every product sold in the EU will carry a Digital Product Passport — textiles alone",
          13, CS_NAVY, italic=False)

    # Slide number
    txbox(sl, Inches(12.5), Inches(7.1), Inches(0.6), Inches(0.25),
          "1", 10, CS_GRAY, align=PP_ALIGN.RIGHT)

    # Bottom attribution
    txbox(sl, Inches(0.65), Inches(6.9), Inches(10.0), Inches(0.3),
          "Gal Marom  |  L'Oréal  |  Berlin DPP Conference 2026",
          11, CS_GRAY)

    notes(sl, "Opening hook: By 2030, every product you buy in the EU will carry a Digital "
              "Product Passport. That's 62.5 billion passports — just in textiles alone. "
              "Today I want to talk about what that actually means for Product Managers — "
              "not the regulation, but the roadmap, the decisions, and the opportunity.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — 2030 Countdown
# ══════════════════════════════════════════════════════════════════════════════
def slide_02():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "The window to act is closing — 2030 is an industrial deadline, not a policy date",
                 "ESPR regulatory timeline and market readiness gap")
    divider(sl)

    # Timeline line
    tl_y = Inches(2.15)
    tl_x = Inches(0.6)
    tl_w = Inches(12.1)
    rect(sl, tl_x, tl_y, tl_w, Pt(2), CS_BORDER)

    milestones = [
        (0.0,  "2025", "Batteries &\nElectronics\nmandatory"),
        (0.28, "2026", "Textiles\nobligations\nbegin"),
        (0.57, "2027–28", "Consumer goods\ndelegated\nacts"),
        (1.0,  "2030", "ESPR full\ncoverage"),
    ]
    for frac, year, label in milestones:
        mx = tl_x + tl_w * frac
        # dot
        dot = sl.shapes.add_shape(9, mx - Inches(0.08), tl_y - Inches(0.08),
                                  Inches(0.16), Inches(0.16))
        dot.fill.solid()
        dot.fill.fore_color.rgb = CS_BLUE
        dot.line.fill.background()
        # year label above
        txbox(sl, mx - Inches(0.5), tl_y - Inches(0.55), Inches(1.0), Inches(0.3),
              year, 13, CS_NAVY, bold=True, align=PP_ALIGN.CENTER)
        # desc below
        txbox(sl, mx - Inches(0.65), tl_y + Inches(0.2), Inches(1.3), Inches(0.65),
              label, 10, CS_GRAY, align=PP_ALIGN.CENTER)

    # 3 stat boxes
    stats = [
        ("ESPR Scope", "Nearly all EU product categories\n(food, feed, pharma excluded)", ""),
        ("46%", "of brands have no concrete\nDPP adoption plan today", "Industry Survey 2026, n=201"),
        ("$1.59B", "tech spend forecast\nfor textile DPP alone", "Industry analysts"),
    ]
    bx = Inches(0.5)
    bw = Inches(3.9)
    by = Inches(3.3)
    bh = Inches(1.5)
    for i, (num, lbl, src) in enumerate(stats):
        bxi = bx + i * (bw + Inches(0.2))
        rect(sl, bxi, by, bw, bh, CS_LGRAY)
        txbox(sl, bxi + Inches(0.1), by + Inches(0.1), bw - Inches(0.2), Inches(0.55),
              num, 28, CS_BLUE, bold=True, align=PP_ALIGN.CENTER)
        txbox(sl, bxi + Inches(0.1), by + Inches(0.62), bw - Inches(0.2), Inches(0.55),
              lbl, 11, CS_GRAY, align=PP_ALIGN.CENTER)
        if src:
            txbox(sl, bxi + Inches(0.1), by + Inches(1.2), bw - Inches(0.2), Inches(0.25),
                  src, 9, CS_GRAY, italic=True, align=PP_ALIGN.CENTER)

    # Quote
    txbox(sl, Inches(0.5), Inches(5.05), Inches(12.33), Inches(0.5),
          '"2030 is not a future problem. From an industrial standpoint, 2030 is tomorrow."',
          14, CS_NAVY, bold=True, italic=True, align=PP_ALIGN.CENTER)

    takeaway(sl, "46% of brands have no DPP plan — the cost of inaction compounds daily")
    footer_bar(sl)
    slide_number(sl, 2)

    notes(sl, "Waiting is the most expensive strategy in the room. The ESPR is not a "
              "distant threat — batteries and electronics are mandatory from 2025. "
              "Textiles follow in 2026. The brands that wait will spend the next 3 years "
              "in compliance catch-up while early movers are on version 3.0 of their DPP strategy.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — PM Framework
# ══════════════════════════════════════════════════════════════════════════════
def slide_03():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Product Managers must own the DPP — not IT, not Legal",
                 "The Feasibility × Viability × Desirability lens")
    divider(sl)

    # Three ovals
    ovals = [
        (Inches(1.5),  Inches(1.6), CS_BLUE,  "FEASIBILITY\nCan we build it?\nAt what cost?"),
        (Inches(5.5),  Inches(1.6), CS_GREEN,  "VIABILITY\nDoes it create value?\nFor whom?"),
        (Inches(9.5),  Inches(1.6), CS_RED,    "DESIRABILITY\nDo consumers want it?\nWill they use it?"),
    ]
    for ox, oy, col, lbl in ovals:
        ov = sl.shapes.add_shape(9, ox, oy, Inches(2.4), Inches(2.4))  # oval
        ov.fill.solid()
        ov.fill.fore_color.rgb = col
        ov.line.fill.background()
        tb = sl.shapes.add_textbox(ox, oy + Inches(0.5), Inches(2.4), Inches(1.5))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = lbl
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = CS_WHITE

    # Center DPP label
    rect(sl, Inches(5.3), Inches(2.5), Inches(2.73), Inches(0.7), CS_NAVY)
    txbox(sl, Inches(5.3), Inches(2.52), Inches(2.73), Inches(0.65),
          "The DPP", 14, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    # Regulation ring label
    txbox(sl, Inches(5.3), Inches(4.2), Inches(2.73), Inches(0.4),
          "↑ Regulation (always present, never the hero)", 11, CS_GRAY,
          italic=True, align=PP_ALIGN.CENTER)

    # Callout
    txbox(sl, Inches(0.5), Inches(4.8), Inches(12.33), Inches(0.5),
          '"DPP is not an IT project. It\'s not a legal project. It\'s a product."',
          16, CS_NAVY, bold=True, italic=True, align=PP_ALIGN.CENTER)

    takeaway(sl, "DPP is not a compliance ticket — it is a product decision")
    footer_bar(sl)
    slide_number(sl, 3)

    notes(sl, "As Product Managers, we apply three lenses to every problem. "
              "Feasibility — can we actually build this at scale? Viability — does it "
              "create real business value? Desirability — will consumers actually use it? "
              "Regulation is always present, but it is never the hero. The DPP lives at "
              "the intersection of all three lenses. That's why PMs must own it.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Iceberg (HERO)
# ══════════════════════════════════════════════════════════════════════════════
def slide_04():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "The QR code is 10% of the problem — the iceberg is the PM's real challenge",
                 "5 hidden layers of operational and technical complexity")
    divider(sl)

    # Above waterline panel
    rect(sl, Inches(0.35), Inches(1.4), Inches(12.63), Inches(0.85), CS_LBLUE)
    txbox(sl, Inches(0.5), Inches(1.42), Inches(8.0), Inches(0.35),
          "Above waterline — Consumer Experience", 13, CS_BLUE, bold=True)
    txbox(sl, Inches(0.5), Inches(1.75), Inches(12.0), Inches(0.35),
          "Clean QR code  ·  Sleek smartphone UI  ·  Product story, recycling info, sustainability score — "
          "\"This is what the conference brochure shows\"",
          11, CS_NAVY, italic=True)

    # 5 numbered finding rows
    layers = [
        ("01", "QR Printing on Packaging",
         "Industrial line speed 300–600 units/min · supplier constraints · ink type · read rates"),
        ("02", "Data Quality in Operations",
         "Who owns the data? How clean is it? Master data governance across 100+ markets"),
        ("03", "Core Data Pipelines",
         "ETL, APIs, real-time vs. batch feeds · latency SLAs · failover architecture"),
        ("04", "Semantic Data Layers",
         "Ontologies, taxonomy, interoperability · EU-aligned data models · versioning"),
        ("05", "Legal Constraints",
         "GDPR · Green Claims Directive · IP protection · market-by-market variation"),
    ]
    row_h = Inches(0.82)
    for i, (num, title, body) in enumerate(layers):
        ry = Inches(2.4) + i * (row_h + Inches(0.05))
        finding_row(sl, Inches(0.35), ry, Inches(12.63), row_h, num, title, body)

    takeaway(sl, "Every layer below the waterline adds cost, timeline, and cross-functional dependencies")
    footer_bar(sl)
    slide_number(sl, 4)

    notes(sl, "The QR code is the tip of the iceberg. Every PM who has shipped a DPP "
              "will tell you: the consumer experience is 10% of the work. The other 90% "
              "lives below the waterline — in your factories, your data pipelines, your "
              "legal teams, and your IT architecture. This slide is your roadmap for the "
              "next 18 months.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Upstream vs. Downstream
# ══════════════════════════════════════════════════════════════════════════════
def slide_05():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Two operational realities — one passport must serve both",
                 "Factory floor constraints vs. digital marketing demands")
    divider(sl)

    # Left column header
    rect(sl, Inches(0.35), Inches(1.45), Inches(5.9), Inches(0.5), CS_BLUE)
    txbox(sl, Inches(0.35), Inches(1.47), Inches(5.9), Inches(0.42),
          "UPSTREAM — Factory Floor", 14, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    # Right column header
    rect(sl, Inches(6.65), Inches(1.45), Inches(6.33), Inches(0.5), CS_GREEN)
    txbox(sl, Inches(6.65), Inches(1.47), Inches(6.33), Inches(0.42),
          "DOWNSTREAM — Marketing & Web", 14, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    # CS_BORDER vertical divider
    rect(sl, Inches(6.3), Inches(1.45), Pt(1.5), Inches(4.5), CS_BORDER)

    # Left bullets
    left_bullets = [
        "Packaging line speeds: 300–600 units per minute",
        "QR printing: in-house vs. external supplier trade-offs",
        "Physical constraints: label size, ink type, read rates",
        "Cost per unit changes every architectural decision",
    ]
    for i, b in enumerate(left_bullets):
        by = Inches(2.1) + i * Inches(0.85)
        rect(sl, Inches(0.35), by, Inches(5.85), Inches(0.72), CS_LGRAY)
        txbox(sl, Inches(0.5), by + Inches(0.08), Inches(5.55), Inches(0.56),
              b, 13, CS_NAVY)

    # Right bullets
    right_bullets = [
        "Brand storytelling vs. compliance language tension",
        "Dynamic content per market and per regulation",
        "1st-party data collection — every scan is an opportunity",
        "Consumer trust is fragile — one bad scan kills it",
    ]
    for i, b in enumerate(right_bullets):
        by = Inches(2.1) + i * Inches(0.85)
        rect(sl, Inches(6.45), by, Inches(6.53), Inches(0.72), CS_LGRAY)
        txbox(sl, Inches(6.6), by + Inches(0.08), Inches(6.2), Inches(0.56),
              b, 13, CS_NAVY)

    takeaway(sl, "The tension between operations and marketing is where PMs earn their keep")
    footer_bar(sl)
    slide_number(sl, 5)

    notes(sl, "A 1-second delay in QR resolution costs you 20% of consumers. "
              "A 6-month data quality delay costs you the product launch. "
              "The upstream and downstream worlds speak different languages. "
              "Your job as a PM is to be fluent in both — and to build the bridge.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — 4 Layers of Granularity
# ══════════════════════════════════════════════════════════════════════════════
def slide_06():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Granularity level is your most consequential architectural decision",
                 "GTIN → SKU → Batch → Serial: exponential complexity, exponential value")
    divider(sl)

    # Table header
    headers = ["Level", "ID Type", "What it enables", "Complexity"]
    col_widths = [Inches(0.8), Inches(2.4), Inches(6.5), Inches(2.6)]
    col_xs = [Inches(0.35)]
    for cw in col_widths[:-1]:
        col_xs.append(col_xs[-1] + cw + Pt(1))

    hdr_h = Inches(0.5)
    hdr_y = Inches(1.45)
    for i, (hdr, cw, cx) in enumerate(zip(headers, col_widths, col_xs)):
        rect(sl, cx, hdr_y, cw, hdr_h, CS_NAVY)
        txbox(sl, cx + Inches(0.08), hdr_y + Inches(0.06), cw - Inches(0.1), hdr_h - Inches(0.1),
              hdr, 13, CS_WHITE, bold=True)

    # Table rows
    rows = [
        (CS_LGRAY,  "①", "EAN / GTIN / UPC",
         "Marketing layer — general product info, brand page, sustainability summary",
         "Low"),
        (CS_WHITE,  "②", "SKU",
         "Logistics layer — variant & stock management, size/color differentiation",
         "Medium"),
        (CS_LGRAY,  "③", "Batch",
         "Mechanical layer — lot recall, quality control, supplier traceability",
         "High"),
        (CS_LBLUE,  "④", "Serial",
         "Unique item layer — full traceability, authentication, resale, circular economy",
         "Exponential"),
    ]
    row_h = Inches(0.87)
    for ri, (bg, num, id_type, enables, complexity) in enumerate(rows):
        ry = hdr_y + hdr_h + ri * (row_h + Pt(1))
        for ci, (cw, cx) in enumerate(zip(col_widths, col_xs)):
            rect(sl, cx, ry, cw, row_h, bg)
            if ci == 0:
                c = CS_BLUE if bg != CS_LBLUE else CS_NAVY
                txbox(sl, cx + Inches(0.05), ry + Inches(0.22), cw - Inches(0.1), Inches(0.4),
                      num, 18, c, bold=True, align=PP_ALIGN.CENTER)
            elif ci == 1:
                txbox(sl, cx + Inches(0.08), ry + Inches(0.2), cw - Inches(0.1), row_h - Inches(0.1),
                      id_type, 13, CS_NAVY, bold=True)
            elif ci == 2:
                txbox(sl, cx + Inches(0.08), ry + Inches(0.15), cw - Inches(0.1), row_h - Inches(0.1),
                      enables, 12, CS_GRAY)
            else:
                bold = (bg == CS_LBLUE)
                col = CS_BLUE if bg == CS_LBLUE else CS_GRAY
                txbox(sl, cx + Inches(0.08), ry + Inches(0.2), cw - Inches(0.1), row_h - Inches(0.1),
                      complexity, 13, col, bold=bold)

    takeaway(sl, "A serialized DPP doubles product lifetime value — but changes your entire industrial model")
    footer_bar(sl)
    slide_number(sl, 6)

    notes(sl, "Moving from GTIN to Serialized changes your entire industrial model — "
              "not just your tech stack. A serialized DPP can double a product's lifetime "
              "value via resale and authentication (Bain & eBay, 2025). A £500 garment "
              "becomes a £1,000 asset. The question is not 'can we do serial?' — "
              "the question is 'are we ready for what serial requires?'")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — OPEX vs CAPEX Matrix
# ══════════════════════════════════════════════════════════════════════════════
def slide_07():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Every DPP solution is a strategic trade-off — volume and ambition determine the answer",
                 "Assessment framework: OPEX vs. CAPEX investment model")
    divider(sl)

    # 2x2 matrix
    mx = Inches(0.35)
    my = Inches(1.5)
    mw = Inches(7.5)
    mh = Inches(4.7)
    hw = mw / 2
    hh = mh / 2

    quadrants = [
        (mx,      my,      CS_LGRAY, "External Serialization\nProvider",
         "High OPEX · Low CAPEX\nFast to market · lower control"),
        (mx + hw, my,      CS_LBLUE, "Hybrid Model",
         "High OPEX + High CAPEX\nMaximum flexibility"),
        (mx,      my + hh, CS_WHITE, "Static QR (GTIN only)",
         "Low cost · Low value\nCompliance minimum"),
        (mx + hw, my + hh, CS_LGRAY, "In-factory Batch/Serial\nPrinting",
         "High CAPEX · Low OPEX at scale\nBest unit economics at volume"),
    ]
    for qx, qy, bg, title, desc in quadrants:
        rect(sl, qx, qy, hw - Pt(1), hh - Pt(1), bg,
             line_color=CS_BORDER, line_width=Pt(1))
        txbox(sl, qx + Inches(0.1), qy + Inches(0.15), hw - Inches(0.2), Inches(0.45),
              title, 12, CS_NAVY, bold=True)
        txbox(sl, qx + Inches(0.1), qy + Inches(0.6), hw - Inches(0.2), Inches(0.7),
              desc, 11, CS_GRAY, italic=True)

    # Axis labels
    txbox(sl, mx, my + mh + Inches(0.05), mw, Inches(0.25),
          "◄  Low CAPEX                         High CAPEX  ►",
          11, CS_NAVY, bold=True, align=PP_ALIGN.CENTER)
    txbox(sl, mx - Inches(0.3), my, Inches(0.3), mh,
          "H\nI\nG\nH\n \nO\nP\nE\nX", 9, CS_NAVY, bold=True)
    txbox(sl, mx - Inches(0.3), my + hh, Inches(0.3), hh,
          "L\nO\nW\n \nO\nP\nE\nX", 9, CS_NAVY, bold=True)

    # Decision triggers right column
    triggers = [
        ("Volume > 10M units/year", "→ Evaluate CAPEX"),
        ("Time to market < 18 months", "→ Lean OPEX"),
        ("High recall risk", "→ Minimum Batch level"),
        ("Resale / auth use case", "→ Serial only"),
    ]
    tx = Inches(8.1)
    ty = Inches(1.5)
    tw = Inches(4.85)
    txbox(sl, tx, ty, tw, Inches(0.35),
          "DECISION TRIGGERS", 11, CS_NAVY, bold=True)
    for i, (cond, action) in enumerate(triggers):
        ry = ty + Inches(0.45) + i * Inches(0.95)
        rect(sl, tx, ry, tw, Inches(0.82), CS_LGRAY)
        txbox(sl, tx + Inches(0.1), ry + Inches(0.06), tw - Inches(0.15), Inches(0.35),
              cond, 12, CS_GRAY)
        txbox(sl, tx + Inches(0.1), ry + Inches(0.4), tw - Inches(0.15), Inches(0.35),
              action, 13, CS_BLUE, bold=True)

    takeaway(sl, "Right answer ≠ cheapest — it is the one aligned with your volume, timeline, and business need")
    footer_bar(sl)
    slide_number(sl, 7)

    notes(sl, "The right answer depends on your volume, your timeline, and your ambition "
              "— not your tech team's preference. At 10M+ units per year, the CAPEX model "
              "pays back within 18 months. Below that threshold, an OPEX serialization "
              "provider gets you to market faster. The matrix is a starting point — "
              "the decision is always contextual.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Why Consumers Care
# ══════════════════════════════════════════════════════════════════════════════
def slide_08():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Consumer demand for DPP is validated, quantified, and growing",
                 "5 data points that make the business case")
    divider(sl)

    stats = [
        ("87%", "of consumers expect\ndetailed supply chain info", "NielsenIQ, 2024"),
        ("56%", "say authentication\nis the #1 DPP feature", "Certilogo, 2024"),
        ("71%", "say DPP adoption would\nincrease brand trust", "Cirpass-2, 2024"),
        ("2×", "product lifetime value\nvia resale & auth", "Bain & eBay, 2025"),
        ("1st\nParty", "every scan converts\nanon buyer → known advocate", "L'Oréal internal"),
    ]
    bw = Inches(2.35)
    bh = Inches(2.6)
    by = Inches(1.55)
    for i, (num, lbl, src) in enumerate(stats):
        bx = Inches(0.35) + i * (bw + Inches(0.15))
        rect(sl, bx, by, bw, bh, CS_LGRAY)
        # number
        txbox(sl, bx, by + Inches(0.1), bw, Inches(0.9),
              num, 36, CS_BLUE, bold=True, align=PP_ALIGN.CENTER)
        # label
        txbox(sl, bx + Inches(0.1), by + Inches(1.0), bw - Inches(0.2), Inches(0.9),
              lbl, 12, CS_GRAY, align=PP_ALIGN.CENTER)
        # source
        txbox(sl, bx + Inches(0.05), by + Inches(1.9), bw - Inches(0.1), Inches(0.45),
              src, 10, CS_GRAY, italic=True, align=PP_ALIGN.CENTER)

    # Headline
    txbox(sl, Inches(0.35), Inches(4.4), Inches(12.63), Inches(0.55),
          '"DPP is not a cost center. It is a customer acquisition and retention engine."',
          16, CS_NAVY, bold=True, italic=True, align=PP_ALIGN.CENTER)

    # EcoBeautyScore mention
    txbox(sl, Inches(0.35), Inches(5.1), Inches(12.63), Inches(0.5),
          "Live example: Garnier France — EcoBeautyScore A–E on every SKU, live QR on packaging",
          13, CS_GRAY, italic=True, align=PP_ALIGN.CENTER)

    takeaway(sl, "DPP is not a cost center — it is a customer acquisition and retention engine")
    footer_bar(sl)
    slide_number(sl, 8)

    notes(sl, "The business case is already built. 87% of consumers expect supply chain "
              "transparency. 71% say a DPP would increase their brand trust. And the most "
              "powerful data point: a single QR scan converts an anonymous retail buyer "
              "into a known first-party contact. That is customer acquisition at zero "
              "marginal cost — on packaging you are already printing.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — GS1 Standard
# ══════════════════════════════════════════════════════════════════════════════
def slide_09():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "GS1 Digital Link is the only scalable infrastructure for DPP at volume",
                 "One physical code → infinite digital destinations, no app required")
    divider(sl)

    # Left column — OLD barcode limitations
    rect(sl, Inches(0.35), Inches(1.48), Inches(5.6), Inches(0.42), CS_LGRAY)
    txbox(sl, Inches(0.5), Inches(1.5), Inches(5.3), Inches(0.35),
          "Traditional 1D Barcode — Limitations", 13, CS_GRAY, bold=True)

    old_items = [
        "Static — cannot be updated after print",
        "Single destination — checkout scanner only",
        "No consumer-facing URL or digital experience",
        "No interoperability with EU regulatory systems",
        "Designed for B2B logistics, not consumer engagement",
    ]
    for i, item in enumerate(old_items):
        iy = Inches(2.0) + i * Inches(0.68)
        rect(sl, Inches(0.35), iy, Inches(5.6), Inches(0.6), CS_LGRAY)
        txbox(sl, Inches(0.55), iy + Inches(0.1), Inches(5.2), Inches(0.42),
              "✗  " + item, 12, CS_RED)

    # Arrow
    txbox(sl, Inches(6.1), Inches(3.2), Inches(0.7), Inches(0.5),
          "→", 36, CS_BLUE, bold=True, align=PP_ALIGN.CENTER)

    # Right column — GS1 advantages
    rect(sl, Inches(6.9), Inches(1.48), Inches(6.08), Inches(0.42), CS_LBLUE)
    txbox(sl, Inches(7.05), Inches(1.5), Inches(5.8), Inches(0.35),
          "GS1 Digital Link — Advantages", 13, CS_BLUE, bold=True)

    new_items = [
        "No app required — native smartphone camera",
        "One code → infinite digital destinations",
        "Dynamic content — update without reprinting",
        "Interoperable across all EU regulatory systems",
        "Turns packaging into a permanent product channel",
    ]
    for i, item in enumerate(new_items):
        iy = Inches(2.0) + i * Inches(0.68)
        rect(sl, Inches(6.9), iy, Inches(6.08), Inches(0.6), CS_LBLUE)
        txbox(sl, Inches(7.1), iy + Inches(0.1), Inches(5.7), Inches(0.42),
              "✓  " + item, 12, CS_GREEN, bold=True)

    # Quote
    txbox(sl, Inches(0.35), Inches(5.6), Inches(12.63), Inches(0.6),
          '"The GS1 Digital Link is not a QR code. It is a URL in a QR code. '
          'The product page never expires. You can update it without touching the packaging."',
          13, CS_NAVY, italic=True, align=PP_ALIGN.CENTER)

    takeaway(sl, "The barcode is 50 years old. The Digital Link replaces it — with no disruption to checkout")
    footer_bar(sl)
    slide_number(sl, 9)

    notes(sl, "At checkout, the GS1 Digital Link reads exactly like a barcode — "
              "the price scanner works identically. But when a consumer scans with their "
              "phone, it routes to a dynamic web experience: ingredients, recycling, "
              "loyalty programs, tutorials. One code. Infinite destinations. No app. "
              "No friction. This is the infrastructure standard for EU-compliant DPP.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — EBS Consortium / Trust
# ══════════════════════════════════════════════════════════════════════════════
def slide_10():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Third-party validation is non-negotiable — consumers distrust brand-owned claims",
                 "73% of consumers distrust brand sustainability claims  (Edelman Trust Barometer)")
    divider(sl)

    # 3-column comparison table
    cols = ["WITHOUT EBS", "WITH EBS CONSORTIUM", "RESULT"]
    col_colors = [CS_RED, CS_BLUE, CS_GREEN]
    cw = Inches(4.0)
    ch = Inches(0.5)
    cy = Inches(1.5)
    cx_start = Inches(0.35)
    gaps = Inches(0.12)

    for i, (col, color) in enumerate(zip(cols, col_colors)):
        cx = cx_start + i * (cw + gaps)
        rect(sl, cx, cy, cw, ch, color)
        txbox(sl, cx + Inches(0.08), cy + Inches(0.08), cw - Inches(0.1), ch - Inches(0.1),
              col, 13, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    row_data = [
        ("Fragmented claims\nacross markets",
         "Harmonized A–E environmental\nimpact score",
         "Single source of truth\nfor all stakeholders"),
        ("Greenwashing risk\nand regulatory exposure",
         "Science-based, automated,\nand auditable methodology",
         "Regulatory compliance\nin every market"),
        ("Consumer distrust —\nclaims are self-reported",
         "Independent third-party\nvalidation and audit trail",
         "Brand equity +\ncredibility at scale"),
        ("No interoperability\nwith EU systems",
         "EU-aligned, GS1-connected,\ncarried on live packaging QR",
         "Future-proof standard\nalready in market"),
    ]
    row_h = Inches(0.85)
    for ri, row in enumerate(row_data):
        ry = cy + ch + ri * (row_h + Pt(1))
        for ci, cell in enumerate(row):
            cx = cx_start + ci * (cw + gaps)
            bg = CS_LGRAY if ri % 2 == 0 else CS_WHITE
            rect(sl, cx, ry, cw, row_h, bg, line_color=CS_BORDER, line_width=Pt(1))
            txbox(sl, cx + Inches(0.1), ry + Inches(0.1), cw - Inches(0.15), row_h - Inches(0.1),
                  cell, 12, CS_NAVY)

    takeaway(sl, "EBS delivers regulatory compliance and brand equity simultaneously")
    footer_bar(sl)
    slide_number(sl, 10)

    notes(sl, "73% of consumers distrust brand-owned sustainability claims. "
              "The EBS Consortium exists to solve exactly that problem. "
              "It is industry-wide, science-based, and EU-aligned. "
              "The A–E score is automated and auditable — it cannot be gamed. "
              "And it lives on the packaging QR code, so every consumer can verify it. "
              "Independent methodology equals credibility that marketing cannot manufacture.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — EBS at L'Oréal
# ══════════════════════════════════════════════════════════════════════════════
def slide_11():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "L'Oréal moved first — 3 years of learning before competitors entered the room",
                 "From sustainability ambition (2013) to live QR code on packaging (2021)")
    divider(sl)

    # Timeline milestones
    milestones = [
        ("2013", "Sustainability\nAmbition Set", "L'Oréal for the\nFuture programme"),
        ("2017", "SPOT Ecodesign\nTool Live", "Internal lifecycle\nassessment platform"),
        ("2020", "PIL Score Live\n+ EBS Created", "Industry consortium\nlaunched"),
        ("2021", "EBS Live on\nPackaging", "A–E score QR on\nGarnier France"),
        ("Now", "Global Scale\n& Expansion", "Full portfolio\ncoverage"),
    ]
    tl_y = Inches(2.0)
    tl_x = Inches(0.5)
    tl_w = Inches(12.3)
    rect(sl, tl_x, tl_y + Inches(0.55), tl_w, Pt(2), CS_BORDER)

    mw = Inches(2.2)
    for i, (year, title, desc) in enumerate(milestones):
        mx = tl_x + i * (tl_w / 4)
        # milestone box
        rect(sl, mx, tl_y, mw, Inches(1.1), CS_LGRAY)
        rect(sl, mx, tl_y, Pt(5), Inches(1.1), CS_BLUE)
        txbox(sl, mx + Inches(0.12), tl_y + Inches(0.05), mw - Inches(0.15), Inches(0.35),
              year, 14, CS_BLUE, bold=True)
        txbox(sl, mx + Inches(0.12), tl_y + Inches(0.38), mw - Inches(0.15), Inches(0.65),
              title, 11, CS_NAVY, bold=True)
        # desc below line
        txbox(sl, mx + Inches(0.05), tl_y + Inches(1.2), mw + Inches(0.2), Inches(0.65),
              desc, 10, CS_GRAY)

    # EBS A-E scoring bar
    ty = Inches(3.2)
    txbox(sl, Inches(0.5), ty, Inches(12.0), Inches(0.35),
          "EcoBeautyScore — A to E Environmental Impact Rating", 13, CS_NAVY, bold=True)

    grades = [
        ("A", CS_GREEN),
        ("B", RGBColor(0x5B, 0xA3, 0x3F)),
        ("C", RGBColor(0xF5, 0xC5, 0x18)),
        ("D", RGBColor(0xF0, 0x80, 0x30)),
        ("E", CS_RED),
    ]
    gw = Inches(2.35)
    gh = Inches(0.7)
    gy = ty + Inches(0.45)
    for i, (grade, color) in enumerate(grades):
        gx = Inches(0.5) + i * (gw + Inches(0.08))
        rect(sl, gx, gy, gw, gh, color)
        txbox(sl, gx, gy, gw, gh,
              grade, 28, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    # Quote
    txbox(sl, Inches(0.5), Inches(4.6), Inches(12.3), Inches(0.6),
          '"We didn\'t wait for the regulation. We moved first — and it gave us 3 years of '
          'learning before our competitors were even in the room."',
          14, CS_NAVY, italic=True, align=PP_ALIGN.CENTER)

    takeaway(sl, "Early movers on DPP will define the standard — fast followers will comply to it")
    footer_bar(sl)
    slide_number(sl, 11)

    notes(sl, "L'Oréal started this journey in 2013 — long before DPP was a regulatory "
              "requirement. The SPOT ecodesign tool, the PIL score, and finally the EBS "
              "Consortium — each step built the capability that made the QR code launch "
              "in 2021 possible. Today, Garnier France carries a live EcoBeautyScore A–E "
              "rating on every product. That is not compliance. That is competitive advantage.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Brand Language
# ══════════════════════════════════════════════════════════════════════════════
def slide_12():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "One data backbone must support infinite brand expressions",
                 "Compliance layer + brand layer + engagement layer")
    divider(sl)

    # Left mockup panel — La Roche-Posay style
    lp = rect(sl, Inches(0.35), Inches(1.5), Inches(4.8), Inches(3.6), CS_LBLUE)
    txbox(sl, Inches(0.5), Inches(1.6), Inches(4.5), Inches(0.4),
          "LA ROCHE-POSAY", 14, CS_BLUE, bold=True)
    txbox(sl, Inches(0.5), Inches(2.0), Inches(4.5), Inches(0.3),
          "Clinical · Clean · Science-backed", 11, CS_GRAY, italic=True)
    txbox(sl, Inches(0.5), Inches(2.45), Inches(4.5), Inches(1.5),
          "EcoBeautyScore: B\nIngredients: EU-verified\nRecycling: Clinical white packaging\nClinical trial data on every SKU",
          12, CS_NAVY)

    # Right mockup panel — Garnier style
    rect(sl, Inches(5.35), Inches(1.5), Inches(4.8), Inches(3.6), CS_LGRAY)
    txbox(sl, Inches(5.5), Inches(1.6), Inches(4.5), Inches(0.4),
          "GARNIER", 14, CS_GREEN, bold=True)
    txbox(sl, Inches(5.5), Inches(2.0), Inches(4.5), Inches(0.3),
          "Natural · Earthy · Accessible", 11, CS_GRAY, italic=True)
    txbox(sl, Inches(5.5), Inches(2.45), Inches(4.5), Inches(1.5),
          "EcoBeautyScore: A\nIngredients: Plant-based sourcing\nRecycling: 100% recyclable\nFarm-to-shelf traceability story",
          12, CS_NAVY)

    # Same data label
    txbox(sl, Inches(5.05), Inches(2.9), Inches(0.5), Inches(0.5),
          "=", 28, CS_BLUE, bold=True, align=PP_ALIGN.CENTER)

    # 3 principle rows
    principles = [
        ("01", "Compliance Layer",
         "Standardized, auditable, interoperable — the same data in every market"),
        ("02", "Brand Layer",
         "Visual DNA, tone of voice, content strategy — feels like the brand, not a form"),
        ("03", "Engagement Layer",
         "Dynamic, contextual, personalized — every scan is a conversation"),
    ]
    for i, (num, title, desc) in enumerate(principles):
        py = Inches(5.25) + i * Inches(0.38)
        rect(sl, Inches(0.35), py, Inches(12.63), Inches(0.32), CS_LGRAY if i % 2 == 0 else CS_WHITE)
        txbox(sl, Inches(0.5), py + Inches(0.04), Inches(0.45), Inches(0.28),
              num, 13, CS_BLUE, bold=True)
        txbox(sl, Inches(1.0), py + Inches(0.04), Inches(2.5), Inches(0.28),
              title, 12, CS_NAVY, bold=True)
        txbox(sl, Inches(3.6), py + Inches(0.04), Inches(9.2), Inches(0.28),
              desc, 12, CS_GRAY)

    takeaway(sl, "Compliance data is dry. Our job is to make it speak the brand's language")
    footer_bar(sl)
    slide_number(sl, 12)

    notes(sl, "The data is the same. The regulation is the same. But La Roche-Posay "
              "speaks clinical precision, and Garnier speaks natural warmth. "
              "The DPP must adapt to the brand — not the other way around. "
              "This is the creative challenge that PMs and brand teams must solve together. "
              "Compliance is the floor. Brand experience is the ceiling.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 13 — Immersive Experiences
# ══════════════════════════════════════════════════════════════════════════════
def slide_13():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "The DPP is a gateway to immersive consumer experiences — not a static label",
                 "Four use cases unlocked by a single QR scan")
    divider(sl)

    use_cases = [
        ("01", "Virtual Try-On (VTO)",
         "Scan → see the lipstick shade on your face via AR. "
         "Every QR becomes a fitting room."),
        ("02", "Hair Diagnostic",
         "Scan → personalized hair care routine based on exact SKU. "
         "Compliance data becomes consultation."),
        ("03", "How to Use",
         "Scan → tutorial video linked to exact product variant. "
         "Reduces returns, increases satisfaction."),
        ("04", "How to Recycle",
         "Scan → geolocated recycling instructions for your city. "
         "Same product, market-specific guidance."),
    ]
    bw = Inches(3.0)
    bh = Inches(2.9)
    by = Inches(1.5)
    for i, (num, title, desc) in enumerate(use_cases):
        bx = Inches(0.35) + i * (bw + Inches(0.15))
        rect(sl, bx, by, bw, bh, CS_LGRAY)
        txbox(sl, bx + Inches(0.1), by + Inches(0.1), bw - Inches(0.2), Inches(0.5),
              num, 28, CS_BLUE, bold=True)
        txbox(sl, bx + Inches(0.1), by + Inches(0.6), bw - Inches(0.2), Inches(0.5),
              title, 13, CS_NAVY, bold=True)
        txbox(sl, bx + Inches(0.1), by + Inches(1.1), bw - Inches(0.2), Inches(1.7),
              desc, 12, CS_GRAY)

    # Callout
    txbox(sl, Inches(0.35), Inches(4.65), Inches(12.63), Inches(0.5),
          '"We turned a compliance QR code into a loyalty mechanic. Every scan is a brand touchpoint we now own."',
          14, CS_NAVY, bold=True, italic=True, align=PP_ALIGN.CENTER)

    # Stat callout
    rect(sl, Inches(0.35), Inches(5.25), Inches(12.63), Inches(0.5), CS_LBLUE)
    txbox(sl, Inches(0.5), Inches(5.27), Inches(12.2), Inches(0.42),
          "~4% A/B test session exposure already shows measurable engagement uplift  "
          "— L'Oréal internal data",
          13, CS_BLUE, bold=True)

    takeaway(sl, "Every scan is a brand touchpoint. We turned compliance into a loyalty mechanic")
    footer_bar(sl)
    slide_number(sl, 13)

    notes(sl, "We tested four DPP use cases in parallel. Virtual try-on, hair diagnostic, "
              "tutorials, and geolocated recycling. Even at 4% session exposure in the "
              "A/B test, we are already seeing measurable engagement uplift. "
              "The compliance QR code is now a brand touchpoint. Every scan is an "
              "interaction we own — no algorithm, no platform dependency.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 14 — Placebo Method
# ══════════════════════════════════════════════════════════════════════════════
def slide_14():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Test the consumer hypothesis before committing to industrial infrastructure",
                 "The Placebo method: validate with zero CAPEX, then scale with confidence")
    divider(sl)

    # CS_BORDER vertical divider
    rect(sl, Inches(6.6), Inches(1.48), Pt(1.5), Inches(4.8), CS_BORDER)

    # LEFT — Stage 1 Placebo
    rect(sl, Inches(0.35), Inches(1.5), Inches(6.1), Inches(0.5), CS_GRAY)
    txbox(sl, Inches(0.5), Inches(1.52), Inches(5.8), Inches(0.42),
          "STAGE 1 — Placebo (Zero CAPEX)", 14, CS_WHITE, bold=True)

    left_items = [
        "Prototype QR sticker on sample packaging",
        "Simple landing page — no backend integration",
        "Measure consumer scan rate, dwell time, CTA clicks",
        "Validate the hypothesis before any industrial investment",
        "Cost: days of effort, not months of engineering",
    ]
    for i, item in enumerate(left_items):
        iy = Inches(2.15) + i * Inches(0.72)
        rect(sl, Inches(0.35), iy, Inches(6.1), Inches(0.62), CS_LGRAY)
        txbox(sl, Inches(0.5), iy + Inches(0.1), Inches(5.8), Inches(0.42),
              item, 12, CS_GRAY)

    # RIGHT — Stage 2 Industrial Scale
    rect(sl, Inches(6.75), Inches(1.5), Inches(6.23), Inches(0.5), CS_BLUE)
    txbox(sl, Inches(6.9), Inches(1.52), Inches(5.95), Inches(0.42),
          "STAGE 2 — Industrial Scale", 14, CS_WHITE, bold=True)

    right_items = [
        "Serialized QR integrated into packaging line",
        "Full data pipeline — ERP, PLM, PIM connected",
        "GS1 Digital Link live with dynamic content",
        "EBS Consortium scoring visible on every scan",
        "Business case validated — scale with confidence",
    ]
    for i, item in enumerate(right_items):
        iy = Inches(2.15) + i * Inches(0.72)
        rect(sl, Inches(6.75), iy, Inches(6.23), Inches(0.62), CS_LBLUE)
        txbox(sl, Inches(6.9), iy + Inches(0.1), Inches(5.95), Inches(0.42),
              item, 12, CS_NAVY, bold=True)

    takeaway(sl, "We validated the business case with a sticker and a landing page")
    footer_bar(sl)
    slide_number(sl, 14)

    notes(sl, "The Placebo method is our most powerful tool. Before we committed to "
              "industrial serialization — before we changed a single packaging line — "
              "we tested with a sticker and a landing page. The consumer behavior data "
              "justified every euro of subsequent investment. Ship a lightweight test. "
              "Measure. Then scale. This is PM thinking applied to DPP.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 15 — Key Takeaways
# ══════════════════════════════════════════════════════════════════════════════
def slide_15():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_WHITE)
    top_bar(sl)
    action_title(sl,
                 "Three decisions every PM must make on DPP — starting this quarter",
                 "")
    divider(sl)

    findings = [
        (CS_BLUE,  "01", "Know your iceberg depth",
         "GTIN → SKU → Batch → Serial. Each level is a strategic decision, not a technical one. "
         "Align granularity with your volume, your timeline, and your business ambition."),
        (CS_GREEN, "02", "Build for standards, not for one regulation",
         "GS1 Digital Link + EBS Consortium = interoperable, future-proof, trusted. "
         "Don't build proprietary — build connected. The standard is the competitive moat."),
        (CS_NAVY,  "03", "Test first, scale fast, delight always",
         "The Placebo method works. Start with the consumer hypothesis. Validate with data. "
         "Then — and only then — commit to the industrial model."),
    ]
    bh = Inches(1.4)
    for i, (col, num, title, body) in enumerate(findings):
        by = Inches(1.55) + i * (bh + Inches(0.15))
        rect(sl, Inches(0.35), by, Inches(12.63), bh, CS_LGRAY)
        rect(sl, Inches(0.35), by, Inches(0.65), bh, col)
        txbox(sl, Inches(0.35), by + Inches(0.35), Inches(0.65), Inches(0.65),
              num, 20, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)
        txbox(sl, Inches(1.1), by + Inches(0.1), Inches(11.7), Inches(0.5),
              title, 15, CS_NAVY, bold=True)
        txbox(sl, Inches(1.1), by + Inches(0.55), Inches(11.7), Inches(0.8),
              body, 12, CS_GRAY)

    # Full-width bottom bar
    rect(sl, 0, Inches(5.95), W, Inches(0.75), CS_NAVY)
    txbox(sl, Inches(0.35), Inches(5.97), Inches(12.63), Inches(0.65),
          "46% of brands have no DPP plan. The early movers are writing the rules. Which side of that number are you on?",
          14, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    footer_bar(sl)
    slide_number(sl, 15)

    notes(sl, "Three questions for every PM in this room. First: what is your granularity "
              "level — GTIN, SKU, Batch, or Serial? Second: are you building on GS1 "
              "Digital Link and EBS, or are you building proprietary? Third: have you "
              "run a Placebo test yet — or are you waiting for the industrial build to "
              "validate your consumer hypothesis? 46% of brands have no plan. "
              "The early movers are writing the rules.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 16 — Q&A
# ══════════════════════════════════════════════════════════════════════════════
def slide_16():
    sl = add_slide()
    rect(sl, 0, 0, W, H, CS_NAVY)
    # Top bar
    rect(sl, 0, 0, W, Pt(8), CS_BLUE)
    # Left accent strip
    rect(sl, 0, 0, Inches(0.4), H, CS_BLUE)

    # Main title
    txbox(sl, Inches(0.65), Inches(0.6), Inches(8.0), Inches(0.85),
          "Let's Talk DPP", 40, CS_WHITE, bold=True)

    # Panel info card
    rect(sl, Inches(0.65), Inches(1.55), Inches(8.5), Inches(1.55), CS_LBLUE)
    txbox(sl, Inches(0.85), Inches(1.65), Inches(8.1), Inches(1.3),
          "Panel: Digital Product Passports as Strategic Infrastructure\n"
          "Unlocking Regulatory Readiness, Circular Innovation, and Value Chain Integration at Scale\n"
          "March 26th, 16:20–17:00 CET  ·  Moderator: Roxy Swails",
          12, CS_NAVY)

    # Conversation starters
    starters = [
        "What's your current granularity level — GTIN, SKU, Batch, or Serial?",
        "Where's your biggest iceberg layer — upstream printing or downstream data quality?",
        "Have you run a Placebo test yet?",
    ]
    txbox(sl, Inches(0.65), Inches(3.3), Inches(8.5), Inches(0.35),
          "Conversation starters:", 13, CS_LBLUE, bold=True)
    for i, starter in enumerate(starters):
        sy = Inches(3.75) + i * Inches(0.78)
        rect(sl, Inches(0.65), sy, Inches(8.5), Inches(0.65), CS_LGRAY)
        txbox(sl, Inches(0.85), sy + Inches(0.1), Inches(8.1), Inches(0.5),
              starter, 13, CS_NAVY)

    # Footer bar
    rect(sl, 0, Inches(7.1), W, Inches(0.4), CS_BLUE)
    txbox(sl, Inches(0.5), Inches(7.12), Inches(12.0), Inches(0.33),
          "Thank you  ·  Berlin DPP Conference 2026  ·  Gal Marom  ·  L'Oréal",
          12, CS_WHITE, bold=True, align=PP_ALIGN.CENTER)

    # Slide number
    txbox(sl, Inches(12.5), Inches(6.75), Inches(0.6), Inches(0.25),
          "16", 10, CS_GRAY, align=PP_ALIGN.RIGHT)

    notes(sl, "Thank you. My three questions for the room: What is your granularity level "
              "right now? Where is your biggest iceberg layer — is it upstream in the "
              "factory, or downstream in data quality? And have you run a Placebo test "
              "yet? I'm here for the next 40 minutes — let's talk DPP.")
    return sl


# ══════════════════════════════════════════════════════════════════════════════
# BUILD ALL SLIDES
# ══════════════════════════════════════════════════════════════════════════════
print("Building 16-slide consulting presentation...")
slide_01()
print("  Slide 1 — Title")
slide_02()
print("  Slide 2 — 2030 Countdown")
slide_03()
print("  Slide 3 — PM Framework")
slide_04()
print("  Slide 4 — Iceberg (HERO)")
slide_05()
print("  Slide 5 — Upstream vs Downstream")
slide_06()
print("  Slide 6 — 4 Layers of Granularity")
slide_07()
print("  Slide 7 — OPEX vs CAPEX Matrix")
slide_08()
print("  Slide 8 — Why Consumers Care")
slide_09()
print("  Slide 9 — GS1 Standard")
slide_10()
print("  Slide 10 — EBS Consortium / Trust")
slide_11()
print("  Slide 11 — EBS at L'Oréal")
slide_12()
print("  Slide 12 — Brand Language")
slide_13()
print("  Slide 13 — Immersive Experiences")
slide_14()
print("  Slide 14 — Placebo Method")
slide_15()
print("  Slide 15 — Key Takeaways")
slide_16()
print("  Slide 16 — Q&A")

# ── Save ───────────────────────────────────────────────────────────────────────
out = "/Users/galmarom/claude/DPP-conference/DPP-Berlin-Consulting.pptx"
prs.save(out)
print(f"\nSaved: {out}")
print(f"Total slides: {len(prs.slides)}")
