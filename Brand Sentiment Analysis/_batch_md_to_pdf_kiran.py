# -*- coding: utf-8 -*-
"""Batch-convert major OnCloud analysis markdowns to PDFs for Kiran/."""
from __future__ import annotations

import re
import traceback
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    ListFlowable,
    ListItem,
    Paragraph,
    Preformatted,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

ROOT = Path(__file__).resolve().parents[1]
BSA = Path(__file__).resolve().parent
OUT = ROOT / "PDFs for Kiran"

# Major notes/analyses — skip wordcount-only helpers
INCLUDE = [
    "OnCloud_Survey_Results_Analysis.md",
    "OnCloud_C2C_Results_Draft.md",
    "OnCloud_Brand_Analysis_Strategy_Draft.md",
    "OnCloud_Brand_Exploratory_FULL_DRAFT.md",
    "OnCloud_Associations_By_Source.md",
    "OnCloud_Association_Valence_Percents.md",
    "OnCloud_Slide4_Evidence.md",
    "OnCloud_C2C_Subreddit_Sentiment_Knowledge.md",
    "OnCloud_C2C_Funny_Informative_Quotes.md",
    "OnCloud_Brand_Associations_Expandable.md",
    "OnCloud_QUOTE_VERIFICATION_LIST.md",
    "OnCloud_IDENTITY_ASSOCIATIONS_STATUS.md",
    "OnCloud_Submission_Packet_Checklist.md",
    "OnCloud_GenAI_Disclosure.md",
    # additional substantial instruments / notes
    "OnCloud_Brand_Exploratory_Report_Outline.md",
    "OnCloud_Qualitative_Interview_Protocol.md",
    "OnCloud_Quantitative_Survey_Questionnaire.md",
    "OnCloud_Perceptual_Map_Sketch.md",
    "OnCloud_Recruitment_Aids.md",
    "OnCloud_Moderator_Guide_Timing.md",
    "OnCloud_Qualtrics_Block_Order.md",
    "OnCloud_Unaided_Aided_Awareness_Coding_Sheet.md",
    "OnCloud_Survey_Analysis_Shell.md",
    "OnCloud_Report_Cover_Page.md",
    "OnCloud_Exhibits/OnCloud_Exhibit_Index.md",
]

SKIP = {
    "OnCloud_Presentation_Slide_WordCounts.md",
}


def esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def inline_md(text: str) -> str:
    """Convert light markdown to reportlab XML; protect code spans from *italic*."""
    placeholders: list[str] = []

    def stash_code(m: re.Match) -> str:
        placeholders.append(
            f'<font face="Courier" size="8">{esc(m.group(1))}</font>'
        )
        return f"\x00CODE{len(placeholders) - 1}\x00"

    t = re.sub(r"`([^`]+)`", stash_code, text)
    t = esc(t)
    t = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<i>\1</i>", t)
    t = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", t)
    for i, val in enumerate(placeholders):
        t = t.replace(f"\x00CODE{i}\x00", val)
    return t


def parse_table(lines: list[str]) -> list[list[str]]:
    rows = []
    for line in lines:
        if re.match(r"^\|?\s*:?-+:?\s*\|", line):
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        rows.append(cells)
    return rows


def build_styles():
    ss = getSampleStyleSheet()
    return {
        "h1": ParagraphStyle(
            "H1K", parent=ss["Heading1"], fontSize=15, spaceAfter=8, spaceBefore=2,
            textColor=colors.HexColor("#0E2841"),
        ),
        "h2": ParagraphStyle(
            "H2K", parent=ss["Heading2"], fontSize=12, spaceAfter=6, spaceBefore=12,
            textColor=colors.HexColor("#156082"),
        ),
        "h3": ParagraphStyle(
            "H3K", parent=ss["Heading3"], fontSize=10.5, spaceAfter=5, spaceBefore=8,
            textColor=colors.HexColor("#0E2841"),
        ),
        "body": ParagraphStyle(
            "BodyK", parent=ss["Normal"], fontSize=8.5, leading=11, spaceAfter=5, alignment=TA_LEFT,
        ),
        "cell": ParagraphStyle("CellK", parent=ss["Normal"], fontSize=7, leading=9),
        "cell_header": ParagraphStyle(
            "CellHK", parent=ss["Normal"], fontSize=7, leading=9,
            textColor=colors.white, fontName="Helvetica-Bold",
        ),
        "bullet": ParagraphStyle("BulletK", parent=ss["Normal"], fontSize=8.5, leading=11, leftIndent=6),
        "code": ParagraphStyle(
            "CodeK", parent=ss["Code"], fontSize=7, leading=8.5, backColor=colors.HexColor("#F4F6F8"),
        ),
    }


def table_flowable(rows: list[list[str]], styles) -> Table:
    data = []
    for i, row in enumerate(rows):
        st = styles["cell_header"] if i == 0 else styles["cell"]
        data.append([Paragraph(inline_md(c), st) for c in row])
    col_count = max((len(r) for r in data), default=1)
    # widen a bit for many columns by shrinking font already; cap width
    usable = 7.1 * inch
    col_w = usable / col_count
    t = Table(data, colWidths=[col_w] * col_count, repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#156082")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F4")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B0B8BF")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    return t


def preprocess(text: str) -> str:
    # Expandable HTML → markdown-ish headings
    text = re.sub(
        r"<details>\s*<summary>\s*(.*?)\s*</summary>",
        r"\n### \1\n\n",
        text,
        flags=re.I | re.S,
    )
    text = re.sub(r"</details>", "\n", text, flags=re.I)
    text = re.sub(r"</?summary>", "", text, flags=re.I)
    text = re.sub(r"</?details>", "", text, flags=re.I)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    return text


def md_to_story(text: str, styles):
    text = preprocess(text)
    story = []
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        if stripped == "---":
            story.append(Spacer(1, 6))
            i += 1
            continue
        if stripped.startswith("# "):
            story.append(Paragraph(inline_md(stripped[2:]), styles["h1"]))
            i += 1
            continue
        if stripped.startswith("## "):
            story.append(Paragraph(inline_md(stripped[3:]), styles["h2"]))
            i += 1
            continue
        if stripped.startswith("### "):
            story.append(Paragraph(inline_md(stripped[4:]), styles["h3"]))
            i += 1
            continue
        if stripped.startswith("#### "):
            story.append(Paragraph(inline_md(stripped[5:]), styles["h3"]))
            i += 1
            continue
        if stripped.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1
            story.append(Preformatted("\n".join(code_lines)[:8000], styles["code"]))
            story.append(Spacer(1, 4))
            continue
        if stripped.startswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            rows = parse_table(table_lines)
            if rows:
                try:
                    story.append(table_flowable(rows, styles))
                except Exception:
                    # fallback: dump as paragraphs if table too wide/odd
                    for r in rows:
                        story.append(Paragraph(inline_md(" | ".join(r)), styles["body"]))
                story.append(Spacer(1, 6))
            continue
        if re.match(r"^[-*]\s+", stripped) or re.match(r"^\d+\.\s+", stripped):
            items = []
            while i < len(lines) and (
                re.match(r"^[-*]\s+", lines[i].strip()) or re.match(r"^\d+\.\s+", lines[i].strip())
            ):
                raw = re.sub(r"^([-*]|\d+\.)\s+", "", lines[i].strip())
                items.append(ListItem(Paragraph(inline_md(raw), styles["bullet"]), leftIndent=10))
                i += 1
            story.append(ListFlowable(items, bulletType="bullet", start="•", leftIndent=12))
            story.append(Spacer(1, 3))
            continue
        # blockquote
        if stripped.startswith(">"):
            quote_parts = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote_parts.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            story.append(Paragraph("<i>" + inline_md(" ".join(quote_parts)) + "</i>", styles["body"]))
            continue

        para = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith("#")
                or nxt.startswith("|")
                or nxt == "---"
                or nxt.startswith("```")
                or nxt.startswith(">")
                or re.match(r"^[-*]\s+", nxt)
                or re.match(r"^\d+\.\s+", nxt)
            ):
                break
            para.append(nxt)
            i += 1
        story.append(Paragraph(inline_md(" ".join(para)), styles["body"]))
    return story


def convert_one(md_path: Path, pdf_path: Path) -> tuple[bool, str]:
    try:
        md = md_path.read_text(encoding="utf-8")
        styles = build_styles()
        doc = SimpleDocTemplate(
            str(pdf_path),
            pagesize=letter,
            leftMargin=0.65 * inch,
            rightMargin=0.65 * inch,
            topMargin=0.6 * inch,
            bottomMargin=0.6 * inch,
            title=md_path.stem,
        )
        story = md_to_story(md, styles)
        if not story:
            story = [Paragraph(esc("(Empty markdown)"), styles["body"])]
        doc.build(story)
        return True, f"OK {pdf_path.name} ({pdf_path.stat().st_size} bytes)"
    except Exception as e:
        return False, f"FAIL {md_path.name}: {e}\n{traceback.format_exc(limit=3)}"


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    created = []
    failed = []
    for rel in INCLUDE:
        if Path(rel).name in SKIP:
            continue
        src = BSA / rel
        if not src.exists():
            failed.append(f"MISSING {rel}")
            continue
        dest = OUT / f"{src.stem}.pdf"
        ok, msg = convert_one(src, dest)
        print(msg)
        if ok:
            created.append(str(dest.resolve()))
        else:
            failed.append(msg)
    manifest = OUT / "_PDF_MANIFEST.txt"
    manifest.write_text(
        "PDFs for Kiran — generated from Brand Sentiment Analysis markdown\n\n"
        + "\n".join(Path(p).name for p in created)
        + ("\n\nFAILURES:\n" + "\n".join(failed) if failed else "\n\nNo failures.\n"),
        encoding="utf-8",
    )
    print("CREATED", len(created))
    print("FAILED", len(failed))
    print("OUT", OUT.resolve())


if __name__ == "__main__":
    main()
