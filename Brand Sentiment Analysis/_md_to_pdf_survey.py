# -*- coding: utf-8 -*-
"""Convert OnCloud_Survey_Results_Analysis.md to PDF via reportlab."""
from __future__ import annotations

import re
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

BASE = Path(__file__).resolve().parent
MD = BASE / "OnCloud_Survey_Results_Analysis.md"
PDF = BASE / "OnCloud_Survey_Results_Analysis.pdf"


def esc(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def inline_md(text: str) -> str:
    """Minimal bold/code to reportlab XML."""
    t = esc(text)
    t = re.sub(r"`([^`]+)`", r'<font face="Courier" size="8">\1</font>', t)
    t = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<i>\1</i>", t)
    return t


def parse_table(lines: list[str]) -> list[list[str]]:
    rows = []
    for line in lines:
        if re.match(r"^\|?\s*:?-+:?\s*\|", line):
            continue  # separator
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        rows.append(cells)
    return rows


def build_styles():
    ss = getSampleStyleSheet()
    styles = {
        "h1": ParagraphStyle(
            "H1Custom",
            parent=ss["Heading1"],
            fontSize=16,
            spaceAfter=10,
            spaceBefore=4,
            textColor=colors.HexColor("#0E2841"),
        ),
        "h2": ParagraphStyle(
            "H2Custom",
            parent=ss["Heading2"],
            fontSize=13,
            spaceAfter=8,
            spaceBefore=14,
            textColor=colors.HexColor("#156082"),
        ),
        "h3": ParagraphStyle(
            "H3Custom",
            parent=ss["Heading3"],
            fontSize=11,
            spaceAfter=6,
            spaceBefore=10,
            textColor=colors.HexColor("#0E2841"),
        ),
        "body": ParagraphStyle(
            "BodyCustom",
            parent=ss["Normal"],
            fontSize=9,
            leading=12,
            spaceAfter=6,
            alignment=TA_LEFT,
        ),
        "cell": ParagraphStyle(
            "CellCustom",
            parent=ss["Normal"],
            fontSize=7.5,
            leading=9.5,
        ),
        "cell_header": ParagraphStyle(
            "CellHeader",
            parent=ss["Normal"],
            fontSize=7.5,
            leading=9.5,
            textColor=colors.white,
            fontName="Helvetica-Bold",
        ),
        "bullet": ParagraphStyle(
            "BulletCustom",
            parent=ss["Normal"],
            fontSize=9,
            leading=12,
            leftIndent=8,
        ),
        "code": ParagraphStyle(
            "CodeCustom",
            parent=ss["Code"],
            fontSize=7.5,
            leading=9,
            backColor=colors.HexColor("#F4F6F8"),
        ),
    }
    return styles


def table_flowable(rows: list[list[str]], styles) -> Table:
    data = []
    for i, row in enumerate(rows):
        style = styles["cell_header"] if i == 0 else styles["cell"]
        data.append([Paragraph(inline_md(c), style) for c in row])
    col_count = max(len(r) for r in data) if data else 1
    usable = 7.0 * inch
    col_w = usable / col_count
    t = Table(data, colWidths=[col_w] * col_count, repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#156082")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, 1), (-1, -1), colors.white),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F4")]),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B0B8BF")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
        )
    )
    return t


def md_to_story(text: str, styles):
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
            story.append(Spacer(1, 8))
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

        # fenced code
        if stripped.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1  # closing fence
            story.append(Preformatted("\n".join(code_lines), styles["code"]))
            story.append(Spacer(1, 6))
            continue

        # table
        if stripped.startswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            rows = parse_table(table_lines)
            if rows:
                story.append(table_flowable(rows, styles))
                story.append(Spacer(1, 8))
            continue

        # bullets
        if re.match(r"^[-*]\s+", stripped) or re.match(r"^\d+\.\s+", stripped):
            items = []
            while i < len(lines) and (
                re.match(r"^[-*]\s+", lines[i].strip()) or re.match(r"^\d+\.\s+", lines[i].strip())
            ):
                raw = re.sub(r"^([-*]|\d+\.)\s+", "", lines[i].strip())
                items.append(ListItem(Paragraph(inline_md(raw), styles["bullet"]), leftIndent=12))
                i += 1
            story.append(ListFlowable(items, bulletType="bullet", start="•", leftIndent=15))
            story.append(Spacer(1, 4))
            continue

        # paragraph (possibly multi-line soft wrap until blank)
        para = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt == "---" or nxt.startswith("```") or re.match(r"^[-*]\s+", nxt) or re.match(r"^\d+\.\s+", nxt):
                break
            para.append(nxt)
            i += 1
        story.append(Paragraph(inline_md(" ".join(para)), styles["body"]))

    return story


def main():
    md = MD.read_text(encoding="utf-8")
    styles = build_styles()
    doc = SimpleDocTemplate(
        str(PDF),
        pagesize=letter,
        leftMargin=0.7 * inch,
        rightMargin=0.7 * inch,
        topMargin=0.65 * inch,
        bottomMargin=0.65 * inch,
        title="On Cloud — Survey Results Analysis",
    )
    story = md_to_story(md, styles)
    doc.build(story)
    print(PDF.resolve())
    print("exists", PDF.exists(), "size", PDF.stat().st_size)


if __name__ == "__main__":
    main()
