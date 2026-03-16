# /pptx Generation Prompt – DPP Berlin Conference
## "Digital Product Passport for Product Managers: Turning Compliance into Customer Value"

> **HOW TO USE:** Run `/pptx` and paste this entire file as the input prompt.
> The PPTX file `DPP conference Berlin.pptx` is in the same folder — reference its visuals as described below.

---

## Meta Instructions for the PPTX Skill

Create a **16-slide, business-grade PowerPoint presentation** for a 30-minute conference talk at the Digital Product Passport Conference in Berlin.

**Tone:** Strategic, pragmatic, business-oriented. Never dry compliance-speak. This is a PM's field report — real decisions, real trade-offs, real scale.
**Audience:** Product Managers, sustainability leads, tech executives — people who know what a QR code is but have never had to print one on 600 million units.
**Story arc:** Start with awe (the scale), build tension (the hidden complexity), offer a framework (PM decision-making), and close with inspiration (compliance as a customer retention engine).

---

## Slide-by-Slide Blueprint

---

### SLIDE 1 — Title Slide
**Title:** Digital Product Passport for Product Managers
**Subtitle:** Turning Compliance into Customer Value
**Visual:** Split background — left half shows a sleek QR scan UI (consumer-facing), right half shows a dense industrial factory line. The contrast is the thesis.
**Bottom bar:** Speaker name | L'Oréal logo | Berlin, 2026
**Wow hook (on-slide stat):**
> "By 2030, every product you buy in the EU will carry a Digital Product Passport. That's 62.5 billion passports — just in textiles alone."

---

### SLIDE 2 — The 2030 Countdown: Clear Intent, Moving Target
**Title:** The Clock Is Running
**Visual:** Horizontal timeline from 2024 → 2030. Mark milestones:
- 2025: Batteries & Electronics — DPP mandatory
- 2026: Textiles obligations begin
- 2027–2028: Consumer goods delegated acts
- 2030: ESPR full coverage

**On-slide stat (large, bold):**
> **"2030 is not a future problem. From an industrial standpoint, 2030 is tomorrow."**

**Supporting stats beneath:**
- ESPR covers nearly all product categories sold in the EU (food, feed, pharma excluded)
- 46% of brands have no concrete DPP adoption plan today *(Industry Survey, 2026, n=201)*

**Speaker note trigger:** "Waiting is the most expensive strategy in the room."

---

### SLIDE 3 — The PM Framework: Our Lens for Today
**Title:** How Product Managers See DPP
**Visual:** Venn diagram — three overlapping circles:
- **Feasibility** (Can we build it? At what cost?)
- **Viability** (Does it create value? For whom?)
- **Desirability** (Do consumers want it? Will they use it?)
- Center intersection: **"The Digital Product Passport"**
- Surrounding ring: **"Regulation"** (dashed circle, always present, never the hero)

**On-slide callout:** "DPP is not an IT project. It's not a legal project. It's a product."

---

### SLIDE 4 — THE ICEBERG OF DPP COMPLEXITY ⬛ [HERO SLIDE]
**Title:** What Everyone Sees vs. What PMs Must Build
**Visual:** Full-slide iceberg illustration.

**ABOVE WATERLINE (10% visible — label: "The Consumer Experience"):**
- Clean QR code graphic
- Sleek smartphone UI (product story, recycling info, sustainability score)
- Label: *"This is what the conference brochure shows"*

**BELOW WATERLINE (90% hidden — stacked layers, each labeled):**
1. QR Printing on Packaging *(industrial speed, supplier constraints)*
2. Data Quality in Operations *(who owns the data? how clean is it?)*
3. Core Data Pipelines *(ETL, APIs, real-time vs. batch feeds)*
4. Semantic Data Layers *(ontologies, taxonomy, interoperability)*
5. Legal Constraints *(GDPR, Green Claims Directive, IP)*

**On-slide quote (large, centered at bottom):**
> "The QR code is the tip. The iceberg is your roadmap."

**Graphic source:** Adapt iceberg visual concept from the existing PPTX slide structure (Slide 10: "Vision: From informative PDP section to interactive DPP experience").

---

### SLIDE 5 — Upstream vs. Downstream: Two Worlds, One System
**Title:** The Currents Below the Surface
**Visual:** Split screen, dark background, cinematic tension.

**LEFT PANEL — "Upstream (Factory Floor)"**
- Icon: conveyor belt / industrial printer
- Bullets:
  - Packaging line speeds: 300–600 units/minute
  - QR printing: in-house vs. external supplier
  - Physical constraints: label size, ink type, read rates
  - Cost per unit changes everything

**RIGHT PANEL — "Downstream (Marketing & Web)"**
- Icon: smartphone / brand website
- Bullets:
  - Brand storytelling vs. compliance language
  - Dynamic content per market / per regulation
  - 1st-party data collection opportunity
  - Consumer trust is fragile — one bad scan kills it

**Center divider text:** "The tension between these two worlds is where PMs earn their keep."

**Wow stat:**
> "A 1-second delay in QR resolution costs you 20% of consumers. A 6-month data quality delay costs you the product launch." *(operational benchmark)*

---

### SLIDE 6 — The 4 Layers of Granularity: How Deep Is Your Iceberg?
**Title:** Your Core Architecture Decision
**Visual:** Inverted pyramid (deepest = most complex, most valuable). Each layer is a distinct color band.

| Layer | ID Type | What it enables | Complexity |
| --- | --- | --- | --- |
| ① | **EAN / GTIN / UPC** | Marketing layer — general product info | Low |
| ② | **SKU** | Logistics layer — variant & stock management | Medium |
| ③ | **Batch** | Mechanical layer — lot recall, quality control | High |
| ④ | **Serial** | Unique item layer — full traceability, resale, authentication | Exponential |

**On-slide callout (pull quote):**
> "Moving from GTIN to Serialized changes your entire industrial model — not just your tech stack."

**Wow stat:**
> A serialized DPP can **double a product's lifetime value** via resale and authentication *(Bain & eBay, 2025)*. A £500 garment becomes a £1,000 asset.

**Graphic reference:** Use pyramid visual style from EBS A–E scoring diagram in existing PPTX (Slide 7 — EBS methodology).

---

### SLIDE 7 — The PM's Decision Matrix: OPEX vs. CAPEX
**Title:** Everything Is Possible. Nothing Is Free.
**Visual:** 2×2 decision matrix grid.

**X-axis:** CAPEX Investment (Low → High)
**Y-axis:** OPEX Commitment (Low → High)

**Four quadrants:**
- Top-left: *"External Serialization Provider"* — high OPEX, low CAPEX, fast to market
- Top-right: *"Hybrid Model"* — high OPEX + high CAPEX, maximum flexibility
- Bottom-left: *"Static QR (GTIN only)"* — low cost, low value, compliance-minimum
- Bottom-right: *"In-factory Batch/Serial Printing"* — high CAPEX, low OPEX at scale

**Callout box:** "The right answer depends on your volume, your timeline, and your ambition — not your tech team's preference."

**Decision triggers listed:**
- Volume > 10M units/year → evaluate CAPEX
- Time to market < 18 months → lean OPEX
- Recall risk high → minimum Batch level required
- Resale/auth use case → Serial is the only answer

---

### SLIDE 8 — Viability: Why Consumers Actually Care
**Title:** The Business Case Is Already There
**Visual:** 5 icons in a row, each with a stat below it.

| Motive | Stat | Source |
| --- | --- | --- |
| Easy Access | 87% of consumers expect detailed supply chain info | NielsenIQ, 2024 |
| Authenticity | 56% say authentication is the #1 DPP feature they want | Certilogo, 2024 |
| Trust | 71% say DPP adoption would increase their brand trust | Cirpass-2, 2024 |
| 1st-Party CRM | A single scan converts anonymous retail buyer → known advocate | L'Oréal internal |
| Resale Value | DPPs can double product lifetime value in fashion | Bain & eBay, 2025 |

**On-slide headline:**
> "DPP is not a cost center. It is a customer acquisition and retention engine."

---

### SLIDE 9 — The GS1 Standard: One Scan, Infinite Possibilities
**Title:** The 50-Year-Old Barcode Is Dead. Long Live the Digital Link.
**Visual:** Animated transition graphic (static mockup for print):
- Left: classic 1D barcode (black & white, old-school)
- Arrow →
- Right: GS1 Digital Link QR (colorful, rich, dynamic)

**Two-column explanation:**
- **At checkout scanner:** reads price (same as always)
- **On consumer smartphone:** routes to dynamic web experience — ingredients, recycling, loyalty, tutorials

**Key advantages listed:**
- No app required — native smartphone camera
- Interoperable across all EU systems
- One physical code → infinite digital destinations
- Turns packaging into a permanent, updatable product channel

**Wow moment:**
> "The GS1 Digital Link is not a QR code. It is a URL embedded in a QR code. The product page never expires. You can update it without touching the packaging."

---

### SLIDE 10 — Trust Through Transparency: The EBS Consortium
**Title:** Why Third-Party Validation Is Non-Negotiable
**Visual:** Logo wall of EBS Consortium member brands (reference existing PPTX Slide 6 — L'Oréal sustainable journey & EBS launch).

**Context:**
- 73% of consumers distrust brand-owned sustainability claims *(Edelman Trust Barometer)*
- The EBS Consortium: industry-wide, science-based, EU-aligned
- Independent methodology = credibility that marketing cannot manufacture

**Three columns:**
- **Without EBS:** fragmented claims, greenwashing risk, regulatory exposure
- **With EBS:** harmonized A–E score, automated, auditable
- **Result:** brand equity + regulatory compliance in one system

**Graphic reference:** EBS A–E scoring interface from PPTX Slide 7 (EcoBeautyScore methodology). Use the QR France Garnier example as a live case.

---

### SLIDE 11 — EBS at L'Oréal: From Pilot to Scale
**Title:** What Industrial-Scale DPP Actually Looks Like
**Visual:** Timeline from existing PPTX (Slide 6 — L'Oréal sustainable journey, 2013 → 2021, EBS goes live). Extend with current state.

**Story beats on slide:**
- 2013: Sustainability ambition set
- 2017: SPOT ecodesign tool live
- 2020: PIL score live; EBS Consortium created
- 2021: EBS goes live — A to E scoring, live QR on packaging

**Scale stats (large, bold):**
- Products scored: across the entire L'Oréal portfolio
- Brands carrying the QR: Garnier France (live case from PPTX Slide 7)
- Coverage: global

**Quote for speaker notes:** "We didn't wait for the regulation. We moved first — and it gave us 3 years of learning before our competitors were even in the room."

---

### SLIDE 12 — Desirability: Speaking the Brand's Language
**Title:** One Backbone. Infinite Brand Expressions.
**Visual:** Side-by-side smartphone mockups — same DPP data, different brand skins:
- Left: La Roche-Posay (clinical, clean, white & blue)
- Right: Garnier (natural, green, earthy)

**The PM insight:**
> "The data is the same. The regulation is the same. The experience must feel like the brand — or consumers won't trust it."

**Three design principles:**
1. **Compliance layer:** Standardized, auditable, interoperable
2. **Brand layer:** Visual DNA, tone of voice, content strategy
3. **Engagement layer:** Dynamic, contextual, personalized

**Reference:** Vision slide from existing PPTX (Slide 10: "From informative PDP section to interactive DPP experience").

---

### SLIDE 13 — The Immersive DPP: Beyond the Ingredient List
**Title:** From Information to Experience
**Visual:** Grid of 4 smartphone screens, each showing a different DPP use case:

1. **Virtual Try-On (VTO):** Scan → see the lipstick shade on your face
2. **Hair Diagnostic:** Scan → personalized hair care routine based on SKU
3. **How to Use:** Scan → tutorial video linked to exact product variant
4. **How to Recycle:** Scan → geolocated recycling instructions for your city

**On-slide callout:**
> "We turned a compliance QR code into a loyalty mechanic. Every scan is a brand touchpoint we now own."

**Stat:**
> Exposed to ~4% of sessions (A/B test baseline) → already generating measurable engagement uplift *(L'Oréal internal, Slide 10 reference).*

---

### SLIDE 14 — Test Fast, Think Big: The Placebo Method
**Title:** You Don't Need a Full DPP to Learn Everything About One
**Visual:** Before/after split:
- Left: "Placebo Pilot" — a fake QR code on a prototype box, linked to a landing page
- Right: "Industrial Scale" — serialized QR on live packaging, connected to a full data pipeline

**The Placebo principle (3 bullets):**
- Ship a lightweight test before committing to infrastructure
- Measure consumer behavior with zero CAPEX
- Use data to justify (or kill) the business case before the tech build

**Why it works:**
> "We tested the consumer hypothesis with a sticker and a landing page. We validated the business case before we spent a single euro on industrial integration."

**Reference:** PPTX Slide 4 — "DPP at PLACEBO" (direct visual reference available).

---

### SLIDE 15 — Key Takeaways: The PM's DPP Compass
**Title:** What to Take Back to Your Team Tomorrow
**Visual:** The three circles (Feasibility, Viability, Desirability) from Slide 3 — now with the iceberg placed behind them, grounding the framework.

**Three takeaways (large, numbered):**

1. **Know your iceberg depth.**
   GTIN → SKU → Batch → Serial. Each level is a strategic decision, not a technical one. Align with your volume, your timeline, your ambition.

2. **Build for standards, not for one regulation.**
   GS1 Digital Link + EBS Consortium = interoperable, future-proof, trusted. Don't build proprietary — build connected.

3. **Test first. Scale fast. Delight always.**
   The Placebo method works. Start with the consumer hypothesis. Validate with data. Then — and only then — commit to the industrial model.

**Closing stat (full-width, bold):**
> "46% of brands have no DPP plan. The early movers are writing the rules. Which side of that number are you on?"

---

### SLIDE 16 — Q&A / Thank You
**Title:** Let's Talk DPP
**Visual:** Clean, minimal. Speaker name + LinkedIn QR code (personal) + L'Oréal logo.
**Panel context (reference PPTX Slide 9):**
> Panel: "Digital Product Passports as Strategic Infrastructure: Unlocking Regulatory Readiness, Circular Innovation, and Value Chain Integration at Scale"
> *March 26th, 16:20–17:00 CET — Moderator: Roxy Swails*

**Three conversation starters on slide:**
- "What's your current granularity level — GTIN, SKU, Batch, or Serial?"
- "Where's your biggest iceberg layer — upstream printing or downstream data quality?"
- "Have you run a Placebo test yet?"

---

## Design System Instructions

**Color palette:**
- Primary: Deep navy `#1A2B4A`
- Accent: Electric teal `#00C4B4`
- Warning/Tension: Amber `#F5A623`
- Neutral: Off-white `#F8F8F8`
- Iceberg above water: Light blue `#B8D4E8`
- Iceberg below water: Deep blue gradient `#1A2B4A` → `#0A1628`

**Typography:**
- Headlines: Bold, 36–44pt, navy
- Body: Regular, 18–22pt
- Stats/Wow numbers: Extra-bold, 48–72pt, teal accent

**Slide layout rules:**
- Max 5 bullet points per slide
- Every slide must have ONE dominant visual
- Stats always displayed larger than body text
- Speaker notes included for every slide (see content above)

**Slide numbering:** Bottom right, small, subtle
**Logo placement:** Bottom left, every slide, small

---

## Appendix: All Stats & Sources (for footnotes/backup)

| Stat | Source | Use on Slide |
| --- | --- | --- |
| 62.5B passports by 2030 (textiles alone) | Industry analysts | Slide 1, 2 |
| 46% of brands have no DPP plan | Industry Survey 2026, n=201 | Slide 2, 15 |
| Mandatory from 2026 — textiles, batteries, electronics | ESPR / twintag | Slide 2 |
| 87% of consumers expect supply chain info | NielsenIQ 2024 | Slide 8 |
| 56% say authentication is #1 DPP feature | Certilogo 2024 | Slide 8 |
| 71% say DPP increases brand trust | Cirpass-2 / Certilogo 2024 | Slide 8 |
| DPP doubles product lifetime value | Bain & eBay 2025 | Slide 6, 8 |
| Dondup: 600,000 products with DPP | renoon | Slide 11 |
| $1.59B tech spend forecast for textile DPP | Industry analysts | Slide 2 |
| ~4% session exposure (L'Oréal A/B) | L'Oréal internal | Slide 13 |

---

*This prompt was generated for the **`/pptx`** skill. Run **`/pptx`** in Claude Code and paste this file to generate the full presentation.*

