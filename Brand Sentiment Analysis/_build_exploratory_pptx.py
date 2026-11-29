# -*- coding: utf-8 -*-
"""Build On Cloud Brand Exploratory PowerPoint with UF MBA theme styling."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(r"C:\Users\Owner\Desktop\UF MBA Y2 Projects\MAR6335 Brand Inventory Project")
OUT = ROOT / "Brand Sentiment Analysis" / "OnCloud_Brand_Exploratory_Presentation.pptx"
COUNTS = ROOT / "Brand Sentiment Analysis" / "OnCloud_Presentation_Slide_WordCounts.md"
THMX = ROOT / "Kyle Conger UF MBA Theme.thmx"

# Theme colors from Kyle Conger UF MBA Theme.thmx (theme/theme/theme1.xml)
DK2 = RGBColor(0x0E, 0x28, 0x41)
LT2 = RGBColor(0xE8, 0xE8, 0xE8)
ACCENT1 = RGBColor(0x15, 0x60, 0x82)
ACCENT2 = RGBColor(0xE9, 0x71, 0x32)
BG = RGBColor(0xEE, 0xF3, 0xF4)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_TITLE = "Aptos Display"
FONT_BODY = "Aptos"


def word_count(text: str) -> int:
    tokens = re.findall(r"[A-Za-z0-9][A-Za-z0-9'’./+\-~%]*", text)
    return len(tokens)


def set_run_font(run, size_pt, bold=False, color=DK2, font_name=FONT_BODY):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "ea", "cs"):
        el = rPr.find(qn(f"a:{tag}"))
        if el is None:
            el = etree.SubElement(rPr, qn(f"a:{tag}"))
        el.set("typeface", font_name)


def add_bg(slide, color=BG):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    spTree = slide.shapes._spTree
    sp = shape._element
    spTree.remove(sp)
    spTree.insert(2, sp)
    return shape


def add_accent_bar(slide):
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.18), Inches(7.5)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT1
    bar.line.fill.background()
    return bar


def add_title(slide, text, top=0.35, left=0.5, width=12.3, size=28, color=DK2):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.7))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    set_run_font(run, size, bold=True, color=color, font_name=FONT_TITLE)
    return box


def add_body(slide, lines, top=1.2, left=0.55, width=12.2, height=5.5, size=20, color=DK2):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(10)
        run = p.add_run()
        run.text = line
        set_run_font(run, size, bold=False, color=color, font_name=FONT_BODY)
    return box


def add_footer(slide, n, total=20):
    box = slide.shapes.add_textbox(Inches(11.6), Inches(7.05), Inches(1.5), Inches(0.35))
    tf = box.text_frame
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = f"{n}/{total}"
    set_run_font(run, 10, bold=False, color=ACCENT1, font_name=FONT_BODY)


def slide_text(title, lines):
    return " ".join([title] + list(lines))


SLIDES = []

SLIDES.append({
    "title_line": "On / On Cloud (On Running)",
    "lines": [
        "Brand Exploratory / Strategy · MAR6335",
        "Caio Rudloff · Giovanni Linscheer · Kyle Conger",
        "Mohammed Mumtaz · Andres Tabosky · Kiran Hendrian",
        "(Logo unavailable in repo — text title)",
    ],
    "kind": "cover",
    "one_line": "Cover — On Cloud + team",
})

SLIDES.append({
    "title_line": "C2C Websites Accessed",
    "lines": [
        "Reddit: r/OnRunning, r/runningshoes, r/askrunningshoegeeks,",
        "r/sneakers, r/runningfashion",
        "~298,854 records; ~12,492 On-relevant hits",
    ],
    "kind": "content",
    "one_line": "C2C websites accessed",
})

SLIDES.append({
    "title_line": "C2C Findings — Associations",
    "lines": [
        "Top image themes: style/fashion, fit/narrow, comfort,",
        "lifestyle, durability",
        "Awareness proxy: strong r/OnRunning presence",
    ],
    "kind": "content",
    "one_line": "C2C findings — associations",
})

SLIDES.append({
    "title_line": "C2C Findings — PQ, Loyalty, Personality",
    "lines": [
        "PQ: fit & durability contested vs Asics/Nike/Hoka",
        "Loyalty: mixed advocacy vs criticism",
        "Personality: Excitement + Sophistication",
        "E1–E4: durability, fit, lifestyle, premium/price",
    ],
    "kind": "content",
    "one_line": "C2C findings — PQ/loyalty/personality",
})

SLIDES.append({
    "title_line": "Qualitative Research Method",
    "lines": [
        "Depth interviews (Zoom/F2F); n≥10",
        "Free elicitation → probes → laddering",
        "Maps CBBE: awareness, associations, PQ, loyalty",
        "Protocol ready; fielding next",
    ],
    "kind": "content",
    "one_line": "Qualitative research method",
})

SLIDES.append({
    "title_line": "Qualitative Findings",
    "lines": [
        "[Qual pending]",
        "No interview findings yet.",
        "Protocol complete; recruitment aids ready.",
    ],
    "kind": "pending",
    "one_line": "Qualitative findings — pending",
})

SLIDES.append({
    "title_line": "Qualitative Findings (cont.)",
    "lines": [
        "[Qual pending]",
        "Image themes, PQ, loyalty TBD after n≥10 interviews.",
    ],
    "kind": "pending",
    "one_line": "Qualitative findings — pending (cont.)",
})

SLIDES.append({
    "title_line": "Survey Method",
    "lines": [
        "Qualtrics web survey; target n≥100",
        "Funnel: unaided → aided → associations → PQ → loyalty",
        "Scales: Strength, Valence, Uniqueness (1–5)",
    ],
    "kind": "content",
    "one_line": "Survey method",
})

SLIDES.append({
    "title_line": "Brand Equity Measures",
    "lines": [
        "Awareness pyramid: TOM → recall → recognition",
        "Associations: A1–A5 provisional + E1–E4 C2C",
        "PQ vs competitors; NPS among On users only",
    ],
    "kind": "content",
    "one_line": "Measures of brand equity components",
})

for label in [
    "Awareness",
    "Associations",
    "Perceived Quality",
    "Loyalty / Personality",
]:
    SLIDES.append({
        "title_line": f"Survey Results — {label}",
        "lines": [
            "[Survey pending]",
            "No fielded means or frequencies yet.",
        ],
        "kind": "pending",
        "one_line": f"Survey results — {label.lower()} pending",
    })

SLIDES.append({
    "title_line": "Equity Summary (C2C Interim Only)",
    "lines": [
        "Awareness: community presence (proxy only)",
        "Associations: style, fit, comfort, lifestyle, durability",
        "PQ contested; loyalty mid-pyramid; Excitement+Sophistication",
    ],
    "kind": "content",
    "one_line": "Summary of brand equity — C2C interim",
})

SLIDES.append({
    "title_line": "Brand Image Matrix",
    "lines": [
        "Template ready; Strength / Valence / Uniqueness empty",
        "[Survey pending] — fill after fielding",
        "A1–A5 still provisional identity anchors",
    ],
    "kind": "pending",
    "one_line": "Brand Image matrix — template/pending",
})

SLIDES.append({
    "title_line": "Gap Analysis (Identity–Image)",
    "lines": [
        "Provisional / pending — no official Identity Matrix",
        "C2C image vs provisional A1–A5 only",
        "[Survey pending] for scored gaps",
    ],
    "kind": "pending",
    "one_line": "Gap analysis — provisional/pending",
})

SLIDES.append({
    "title_line": "Voice of the Customer (C2C)",
    "lines": [
        "Lifestyle/suburbia shoe vs performance models",
        "Comfort praised; fit/narrow & durability friction",
        "Premium price often debated vs Asics/Nike",
    ],
    "kind": "content",
    "one_line": "Voice of the Customer — from C2C",
})

SLIDES.append({
    "title_line": "Key Incongruities (Provisional)",
    "lines": [
        "C2C vs provisional identity only — not official Inventory",
        "Lifestyle/style may outrun Swiss/CloudTec cues",
        "Fit & durability emerge as image risks",
    ],
    "kind": "content",
    "one_line": "Key incongruities — C2C vs provisional identity",
})

SLIDES.append({
    "title_line": "Strategy Recommendations (1)",
    "lines": [
        "Clarify line jobs: lifestyle Cloud 5/6 vs performance SKUs",
        "Protect running credibility with model-specific cues",
        "Confirm with survey before locking spend",
    ],
    "kind": "content",
    "one_line": "Strategy recommendations (1)",
})

SLIDES.append({
    "title_line": "Strategy Recommendations (2)",
    "lines": [
        "Close fit & durability objections (PQ POPs)",
        "Keep design/CloudTec as potential POD if unique",
        "Build loyalty via NPS among On users + repertoire care",
    ],
    "kind": "content",
    "one_line": "Strategy recommendations (2)",
})

assert len(SLIDES) == 20

counts = []
for i, s in enumerate(SLIDES, 1):
    full = slide_text(s["title_line"], s["lines"])
    wc = word_count(full)
    counts.append((i, s["title_line"], wc, full, s["one_line"]))
    if wc > 30:
        print(f"FAIL slide {i}: {wc} words — {full}")

over = [c for c in counts if c[2] > 30]
if over:
    raise SystemExit(f"{len(over)} slides over 30 words")

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]

for i, s in enumerate(SLIDES, 1):
    slide = prs.slides.add_slide(blank)

    if s["kind"] == "cover":
        add_bg(slide, DK2)
        stripe = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.2)
        )
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = ACCENT2
        stripe.line.fill.background()
        add_title(slide, s["title_line"], top=2.0, left=0.8, width=11.5, size=36, color=WHITE)
        add_body(slide, s["lines"], top=3.0, left=0.8, width=11.5, height=3.5, size=16, color=LT2)
    else:
        add_bg(slide, BG)
        add_accent_bar(slide)
        top_line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.18), Inches(0), Inches(13.153), Inches(0.08)
        )
        top_line.fill.solid()
        top_line.fill.fore_color.rgb = ACCENT1
        top_line.line.fill.background()
        title_color = ACCENT2 if s["kind"] == "pending" else DK2
        add_title(slide, s["title_line"], top=0.4, left=0.55, width=12.2, size=26, color=title_color)
        body_color = ACCENT1 if s["kind"] == "pending" else DK2
        add_body(slide, s["lines"], top=1.35, left=0.55, width=12.2, height=5.2, size=20, color=body_color)
        add_footer(slide, i)

    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = ""

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(str(OUT))
print(f"Saved {OUT}")

with zipfile.ZipFile(THMX, "r") as zth:
    theme_xml = zth.read("theme/theme/theme1.xml")

tmp = OUT.with_suffix(".pptx.tmp")
with zipfile.ZipFile(OUT, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "ppt/theme/theme1.xml":
            data = theme_xml
        zout.writestr(item, data)
tmp.replace(OUT)
print("Injected theme1.xml from Kyle Conger UF MBA Theme.thmx")

lines_md = [
    "# On Cloud Brand Exploratory — Slide Word Counts",
    "",
    "Strict limit: **≤30 words per slide** (all on-slide text including title).",
    "Theme: colors/fonts matched from `Kyle Conger UF MBA Theme.thmx`; `theme1.xml` injected into PPTX.",
    "Logo: not found in repo — cover uses text title.",
    "",
    "| Slide | One-line title | Word count | ≤30? |",
    "| --- | --- | ---: | --- |",
]
for i, title, wc, full, one in counts:
    ok = "Yes" if wc <= 30 else "NO"
    lines_md.append(f"| {i} | {one} | {wc} | {ok} |")

lines_md.append("")
lines_md.append("## Full text per slide (for audit)")
lines_md.append("")
for i, title, wc, full, one in counts:
    lines_md.append(f"### Slide {i} ({wc} words)")
    lines_md.append("")
    lines_md.append(f"> {full}")
    lines_md.append("")

COUNTS.write_text("\n".join(lines_md), encoding="utf-8")
print(f"Wrote {COUNTS}")
print("Word counts:", [c[2] for c in counts])
print("Max:", max(c[2] for c in counts))
