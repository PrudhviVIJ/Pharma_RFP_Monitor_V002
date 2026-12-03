from pathlib import Path
import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK
from docx.shared import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    KeepTogether, PageBreak, Paragraph, Preformatted, SimpleDocTemplate,
    Spacer, Table, TableStyle,
)

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "PROJECT_DOCUMENTATION.md"
DOCX_OUT = ROOT / "PROJECT_DOCUMENTATION.docx"
PDF_OUT = ROOT / "PROJECT_DOCUMENTATION.pdf"


def clean_inline(value: str) -> str:
    value = re.sub(r"\[([^]]+)\]\([^)]*\)", r"\1", value)
    value = value.replace("`", "")
    value = value.replace("**", "")
    return value.strip()


def parse_blocks(lines):
    blocks = []
    i = 0
    while i < len(lines):
        line = lines[i].rstrip("\n")
        if not line.strip():
            i += 1
            continue
        if line.startswith("```"):
            language = line[3:].strip()
            i += 1
            code = []
            while i < len(lines) and not lines[i].startswith("```"):
                code.append(lines[i].rstrip("\n"))
                i += 1
            i += 1
            blocks.append(("code", language, "\n".join(code)))
            continue
        heading = re.match(r"^(#{1,4})\s+(.*)$", line)
        if heading:
            blocks.append(("heading", len(heading.group(1)), clean_inline(heading.group(2))))
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].lstrip().startswith("|"):
            table = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row = [clean_inline(cell) for cell in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r"\s*:?-+:?\s*", cell) for cell in row):
                    table.append(row)
                i += 1
            blocks.append(("table", table))
            continue
        if line.startswith("- "):
            items = []
            while i < len(lines) and lines[i].startswith("- "):
                items.append(clean_inline(lines[i][2:]))
                i += 1
            blocks.append(("bullets", items))
            continue
        if re.match(r"^\d+\.\s+", line):
            items = []
            while i < len(lines) and re.match(r"^\d+\.\s+", lines[i]):
                items.append(clean_inline(re.sub(r"^\d+\.\s+", "", lines[i])))
                i += 1
            blocks.append(("numbers", items))
            continue
        paragraph = [line.strip()]
        i += 1
        while i < len(lines) and lines[i].strip() and not re.match(r"^(#{1,4})\s|^```|^- |^\d+\.\s+|^\|", lines[i]):
            paragraph.append(lines[i].strip())
            i += 1
        blocks.append(("paragraph", clean_inline(" ".join(paragraph))))
    return blocks


def build_docx(blocks):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)
    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(9.5)
    styles["Title"].font.name = "Aptos Display"
    styles["Title"].font.size = Pt(24)
    for kind, *data in blocks:
        if kind == "heading":
            level, text = data
            style = "Title" if level == 1 else f"Heading {min(level, 3)}"
            doc.add_paragraph(text, style=style)
        elif kind == "paragraph":
            doc.add_paragraph(data[0])
        elif kind in {"bullets", "numbers"}:
            style = "List Bullet" if kind == "bullets" else "List Number"
            for item in data[0]:
                doc.add_paragraph(item, style=style)
        elif kind == "code":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            run = p.add_run(data[0])
            run.font.name = "Consolas"
            run.font.size = Pt(8)
            p.add_run("\n")
            run = p.add_run(data[1])
            run.font.name = "Consolas"
            run.font.size = Pt(8)
        elif kind == "table":
            rows = data[0]
            if not rows:
                continue
            table = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.style = "Table Grid"
            for r_idx, row in enumerate(rows):
                for c_idx, value in enumerate(row):
                    table.cell(r_idx, c_idx).text = value
                    for run in table.cell(r_idx, c_idx).paragraphs[0].runs:
                        run.font.size = Pt(8)
                        if r_idx == 0:
                            run.bold = True
    doc.save(DOCX_OUT)


def pdf_styles():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="DocTitle", parent=styles["Title"], alignment=TA_CENTER, fontSize=20, leading=24, spaceAfter=14))
    styles.add(ParagraphStyle(name="DocH2", parent=styles["Heading2"], fontSize=14, leading=17, spaceBefore=12, spaceAfter=6))
    styles.add(ParagraphStyle(name="DocH3", parent=styles["Heading3"], fontSize=11, leading=14, spaceBefore=8, spaceAfter=4))
    styles.add(ParagraphStyle(name="DocBody", parent=styles["BodyText"], fontSize=8.7, leading=11.2, spaceAfter=5))
    styles.add(ParagraphStyle(name="DocBullet", parent=styles["BodyText"], fontSize=8.7, leading=11.2, leftIndent=12, firstLineIndent=-7, spaceAfter=3))
    styles.add(ParagraphStyle(name="DocCode", fontName="Courier", fontSize=7.2, leading=9, leftIndent=8, rightIndent=8, backColor=colors.HexColor("#F2F4F7"), borderPadding=5, spaceAfter=6))
    return styles


def pdf_text(value):
    value = clean_inline(value)
    return (value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def build_pdf(blocks):
    styles = pdf_styles()
    story = []
    for kind, *data in blocks:
        if kind == "heading":
            level, text = data
            story.append(Paragraph(pdf_text(text), styles["DocTitle" if level == 1 else "DocH2" if level == 2 else "DocH3"]))
        elif kind == "paragraph":
            story.append(Paragraph(pdf_text(data[0]), styles["DocBody"]))
        elif kind in {"bullets", "numbers"}:
            for index, item in enumerate(data[0], 1):
                prefix = "•" if kind == "bullets" else f"{index}."
                story.append(Paragraph(f"{prefix} {pdf_text(item)}", styles["DocBullet"]))
        elif kind == "code":
            story.append(Preformatted(data[1], styles["DocCode"]))
        elif kind == "table":
            rows = data[0]
            if not rows:
                continue
            table_data = [[Paragraph(pdf_text(cell), styles["DocBody"]) for cell in row] for row in rows]
            table = Table(table_data, repeatRows=1, hAlign="LEFT")
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9EAF7")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#9AA4B2")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))
            story.extend([Spacer(1, 3), table, Spacer(1, 7)])
    doc = SimpleDocTemplate(str(PDF_OUT), pagesize=A4, rightMargin=15 * mm, leftMargin=15 * mm, topMargin=15 * mm, bottomMargin=15 * mm, title="Pharma RFP Monitor Project Documentation")
    doc.build(story)


def main():
    blocks = parse_blocks(SOURCE.read_text(encoding="utf-8").splitlines())
    build_docx(blocks)
    build_pdf(blocks)
    print(DOCX_OUT)
    print(PDF_OUT)


if __name__ == "__main__":
    main()
