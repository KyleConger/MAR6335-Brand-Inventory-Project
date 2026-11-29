"""Build the On Cloud Brand Exploratory deck with PowerPoint COM.

Applies `Kyle Conger UF MBA Theme.thmx` via Presentation.ApplyTheme, then adds
every slide from the theme's slide-master CustomLayouts and writes text only
into layout placeholders (no free-floating text boxes, no speaker notes).
"""

import os
import re
import sys

import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
THMX = os.path.join(ROOT, "Kyle Conger UF MBA Theme.thmx")
OUT = os.path.join(HERE, "OnCloud_Brand_Exploratory_Presentation.pptx")
PREVIEW_DIR = os.path.join(os.environ.get("TEMP", HERE), "oncloud_deck_preview")

MAX_WORDS = 30
PENDING = "[Pending]"

# Each slide: (layout name, title, [placeholder bodies...]).
# A body is a list of lines; a line starting with ">" is an indented sub-bullet.
SLIDES = [
    ("Title Slide", "On Cloud (On Running)", [[
        "Brand Exploratory · MAR6335",
        "Caio Rudloff · Giovanni Linscheer · Kyle Conger",
        "Mohammed Mumtaz · Andres Tabosky · Kiran Hendrian",
    ]]),
    ("Inverted Split Two Content", "C2C Websites Accessed", [
        ["r/OnRunning", "r/runningshoes", "r/askrunningshoegeeks", "r/sneakers", "r/runningfashion"],
        ["Reddit (C2C forums)", "~298k records mined", "~12.5k On-relevant hits"],
    ]),
    ("Title and Content", "C2C Findings: Brand Associations", [[
        "Ranked by mention frequency:",
        ">Style / fashion leads volume",
        ">Fit / narrow sizing",
        ">Comfort",
        ">Everyday lifestyle wear",
        ">Durability",
    ]]),
    ("Two Content", "C2C Findings: Quality, Loyalty, Personality", [
        ["Perceived quality", ">Fit and durability contested vs. Asics, Nike, Hoka"],
        ["Loyalty: mixed advocacy and criticism", "Personality: Excitement + Sophistication"],
    ]),
    ("Title and Content", "Qualitative Research Method", [[
        "Depth interviews, n ≥ 10 (Zoom / in person)",
        "Free elicitation → probes → laddering",
        "Maps CBBE: awareness, associations, quality, loyalty",
        "Protocol ready; fielding next",
    ]]),
    ("Left Title and Content", "Qualitative Findings: Brand Image", [[
        f"{PENDING} Interviews not yet fielded",
        "Will report: free associations, image themes",
    ]]),
    ("Left Title and Content", "Qualitative Findings: Quality & Loyalty", [[
        f"{PENDING} Awaiting n ≥ 10 interviews",
        "Will report: perceived quality, loyalty ladders",
    ]]),
    ("Title and Content", "Survey Method", [[
        "Qualtrics web survey; target n ≥ 100",
        "Funnel: unaided → aided → associations → quality → loyalty",
        "Association scales: strength, valence, uniqueness (1–5)",
    ]]),
    ("Inverted Split Two Content", "Brand Equity Measures", [
        ["Awareness: top-of-mind → recall → recognition", "Associations: provisional A1–A5 + C2C E1–E4"],
        ["Perceived quality vs. competitors", "Loyalty: NPS among On users"],
    ]),
    ("Left Title and Content", "Survey Results: Awareness", [[
        f"{PENDING} Survey not yet fielded",
        "Unaided / aided recall frequencies to come",
    ]]),
    ("Left Title and Content", "Survey Results: Associations", [[
        f"{PENDING} Survey not yet fielded",
        "Strength, valence, uniqueness means to come",
    ]]),
    ("Left Title and Content", "Survey Results: Perceived Quality", [[
        f"{PENDING} Survey not yet fielded",
        "On vs. competitor quality ratings to come",
    ]]),
    ("Left Title and Content", "Survey Results: Loyalty & Personality", [[
        f"{PENDING} Survey not yet fielded",
        "NPS and personality scores to come",
    ]]),
    ("Two Content", "Equity Summary (C2C Interim)", [
        ["Awareness: strong community presence (proxy)", "Associations: style, fit, comfort, lifestyle, durability"],
        ["Quality: contested", "Loyalty: mixed", "Personality: Excitement + Sophistication"],
    ]),
    ("Left Title and Content", "Brand Image Matrix", [[
        f"{PENDING} Template built; cells empty",
        "Fill strength, valence, uniqueness after survey",
    ]]),
    ("Left Title and Content", "Identity–Image Gap Analysis", [[
        f"{PENDING} Requires survey image scores",
        "Compare against provisional identity A1–A5",
    ]]),
    ("Title and Content", "Voice of the Customer (C2C)", [[
        "Seen as lifestyle shoe vs. performance models",
        "Comfort praised",
        "Fit and durability frustrate",
        "Premium price debated vs. Asics, Nike",
    ]]),
    ("Inverted Split Two Content", "Key Incongruities", [
        ["Provisional identity", ">Swiss-engineered innovation, cloud ride"],
        ["C2C image", ">Style and lifestyle dominate", ">Fit, durability emerge as risks"],
    ]),
    ("Right Title and Content", "Strategy Recommendations (1)", [[
        "Clarify lines: lifestyle vs. performance models",
        "Protect running credibility with model-specific cues",
        "Validate with survey before committing spend",
    ]]),
    ("Right Title and Content", "Strategy Recommendations (2)", [[
        "Neutralize fit and durability objections (points of parity)",
        "Test CloudTec design as point of difference",
        "Build loyalty: track NPS among On users",
    ]]),
]

PP_PLACEHOLDER_TITLE_TYPES = {1, 3}  # ppPlaceholderTitle, ppPlaceholderCenterTitle
PP_PLACEHOLDER_BODY_TYPES = {2, 4, 7}  # ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject


def word_count(text):
    return sum(1 for tok in text.split() if re.search(r"[A-Za-z0-9]", tok))


def slide_text(title, bodies):
    lines = [title] + [ln.lstrip(">") for body in bodies for ln in body]
    return " ".join(lines)


def layout_by_name(pres, name):
    layouts = pres.SlideMaster.CustomLayouts
    for i in range(1, layouts.Count + 1):
        if layouts(i).Name.strip() == name:
            return layouts(i)
    raise KeyError(f"Layout '{name}' not found in theme")


def fill_body(shape, lines):
    tr = shape.TextFrame.TextRange
    tr.Text = "\r".join(ln.lstrip(">") for ln in lines)
    for i, ln in enumerate(lines, start=1):
        para = tr.Paragraphs(i)
        para.IndentLevel = 2 if ln.startswith(">") else 1
        if ln.startswith(PENDING):
            para.Characters(1, len(PENDING)).Font.Bold = True


def main():
    counts = []
    for idx, (_, title, bodies) in enumerate(SLIDES, start=1):
        n = word_count(slide_text(title, bodies))
        counts.append(n)
        if n > MAX_WORDS:
            sys.exit(f"Slide {idx} has {n} words (> {MAX_WORDS})")
    assert len(SLIDES) == 20

    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Add(WithWindow=False)
    try:
        pres.ApplyTheme(THMX)

        for idx, (layout_name, title, bodies) in enumerate(SLIDES, start=1):
            slide = pres.Slides.AddSlide(idx, layout_by_name(pres, layout_name))
            titles, body_shapes = [], []
            for j in range(1, slide.Shapes.Placeholders.Count + 1):
                ph = slide.Shapes.Placeholders(j)
                t = ph.PlaceholderFormat.Type
                if t in PP_PLACEHOLDER_TITLE_TYPES:
                    titles.append(ph)
                elif t in PP_PLACEHOLDER_BODY_TYPES:
                    body_shapes.append(ph)
            body_shapes.sort(key=lambda s: (s.Left, s.Top))
            if len(titles) != 1 or len(body_shapes) != len(bodies):
                raise RuntimeError(f"Slide {idx}: placeholder mismatch on layout '{layout_name}'")
            titles[0].TextFrame.TextRange.Text = title
            for shape, lines in zip(body_shapes, bodies):
                fill_body(shape, lines)

            if idx > 1:
                slide.HeadersFooters.SlideNumber.Visible = True

        if os.path.exists(OUT):
            os.remove(OUT)
        pres.SaveAs(OUT)

        os.makedirs(PREVIEW_DIR, exist_ok=True)
        for idx in range(1, pres.Slides.Count + 1):
            pres.Slides(idx).Export(os.path.join(PREVIEW_DIR, f"slide{idx:02d}.png"), "PNG", 1280, 720)

        # Audit: no non-placeholder shapes, no notes text, theme fonts resolved.
        for idx in range(1, pres.Slides.Count + 1):
            s = pres.Slides(idx)
            for sh in s.Shapes:
                if sh.Type != 14:  # msoPlaceholder
                    raise RuntimeError(f"Slide {idx}: non-placeholder shape '{sh.Name}'")
            if s.HasNotesPage and s.NotesPage.Shapes.Placeholders.Count >= 2:
                if s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text.strip():
                    raise RuntimeError(f"Slide {idx}: notes present")
        s3 = pres.Slides(3)
        print("Layout per slide:", [pres.Slides(i).CustomLayout.Name for i in range(1, pres.Slides.Count + 1)])
        print("Title font:", s3.Shapes.Placeholders(1).TextFrame.TextRange.Font.Name,
              "| Body font:", s3.Shapes.Placeholders(2).TextFrame.TextRange.Font.Name)
        print("Theme major/minor:", pres.SlideMaster.Theme.ThemeFontScheme.MajorFont(1).Name,
              "/", pres.SlideMaster.Theme.ThemeFontScheme.MinorFont(1).Name)
        print("Word counts:", counts, "max", max(counts))
        print("Saved:", OUT)
        print("Previews:", PREVIEW_DIR)
    finally:
        pres.Close()


if __name__ == "__main__":
    main()
