from pathlib import Path
import html
import re

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
)


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "docs" / "USER_GUIDE.md"
OUTPUT = ROOT / "TheoryCashing_User_Guide.pdf"

NAVY = colors.HexColor("#17365D")
BLUE = colors.HexColor("#4472C4")
PALE_BLUE = colors.HexColor("#D9EAF7")
MUTED = colors.HexColor("#536273")
LIGHT_LINE = colors.HexColor("#CBD5E1")


def register_fonts():
    fonts = Path("C:/Windows/Fonts")
    regular = fonts / "segoeui.ttf"
    bold = fonts / "segoeuib.ttf"
    if regular.exists() and bold.exists():
        pdfmetrics.registerFont(TTFont("TheorySans", str(regular)))
        pdfmetrics.registerFont(TTFont("TheorySans-Bold", str(bold)))
        return "TheorySans", "TheorySans-Bold"
    return "Helvetica", "Helvetica-Bold"


BODY_FONT, BOLD_FONT = register_fonts()


def inline_markup(text):
    text = html.escape(text, quote=False)
    text = re.sub(r"\[([^]]+)\]\(([^)]+)\)", r'<link href="\2" color="#2F5597">\1</link>', text)
    text = re.sub(r"`([^`]+)`", r'<font name="Courier">\1</font>', text)
    text = re.sub(r"\*\*([^*]+)\*\*", rf'<font name="{BOLD_FONT}">\1</font>', text)
    return text


styles = getSampleStyleSheet()
styles.add(ParagraphStyle(
    "GuideBody", parent=styles["BodyText"], fontName=BODY_FONT,
    fontSize=9.6, leading=14.2, textColor=colors.HexColor("#243447"),
    spaceAfter=7,
))
styles.add(ParagraphStyle(
    "GuideH1", parent=styles["Heading1"], fontName=BOLD_FONT,
    fontSize=19, leading=23, textColor=NAVY, spaceBefore=12, spaceAfter=9,
    keepWithNext=True,
))
styles.add(ParagraphStyle(
    "GuideH2", parent=styles["Heading2"], fontName=BOLD_FONT,
    fontSize=13, leading=16, textColor=BLUE, spaceBefore=10, spaceAfter=6,
    keepWithNext=True,
))
styles.add(ParagraphStyle(
    "GuideBullet", parent=styles["GuideBody"], leftIndent=16,
    firstLineIndent=-9, bulletIndent=7, spaceAfter=4,
))
styles.add(ParagraphStyle(
    "GuideQuote", parent=styles["GuideBody"], leftIndent=18, rightIndent=18,
    borderColor=BLUE, borderWidth=0, borderPadding=8,
    backColor=PALE_BLUE, textColor=NAVY, fontName=BOLD_FONT,
    spaceBefore=6, spaceAfter=10,
))
styles.add(ParagraphStyle(
    "CoverTitle", parent=styles["Title"], fontName=BOLD_FONT,
    fontSize=30, leading=34, alignment=TA_CENTER, textColor=NAVY,
    spaceAfter=10,
))
styles.add(ParagraphStyle(
    "CoverSubtitle", parent=styles["BodyText"], fontName=BODY_FONT,
    fontSize=14, leading=20, alignment=TA_CENTER, textColor=MUTED,
))


def header_footer(canvas, doc):
    canvas.saveState()
    width, height = letter
    if doc.page > 1:
        canvas.setStrokeColor(LIGHT_LINE)
        canvas.line(doc.leftMargin, height - 0.55 * inch, width - doc.rightMargin, height - 0.55 * inch)
        canvas.setFont(BODY_FONT, 8)
        canvas.setFillColor(MUTED)
        canvas.drawString(doc.leftMargin, height - 0.42 * inch, "TheoryCashing User Guide")
        canvas.drawRightString(width - doc.rightMargin, 0.42 * inch, f"Page {doc.page}")
    canvas.saveState()
    canvas.setFillColor(BLUE)
    canvas.rect(0, height - 0.14 * inch, width, 0.14 * inch, fill=1, stroke=0)
    canvas.restoreState()
    canvas.restoreState()


def parse_markdown(lines):
    story = []
    paragraph = []

    def flush():
        if paragraph:
            story.append(Paragraph(inline_markup(" ".join(paragraph)), styles["GuideBody"]))
            paragraph.clear()

    for raw in lines:
        line = raw.rstrip()
        if not line:
            flush()
            continue
        if line.startswith("# "):
            flush()
            # The document title is already presented on the cover.
            continue
        if line.startswith("## "):
            flush()
            story.append(Paragraph(inline_markup(line[3:]), styles["GuideH1"]))
            continue
        if line.startswith("### "):
            flush()
            story.append(Paragraph(inline_markup(line[4:]), styles["GuideH2"]))
            continue
        if line.startswith("> "):
            flush()
            story.append(Paragraph(inline_markup(line[2:]), styles["GuideQuote"]))
            continue
        bullet = re.match(r"^[-*] (.+)$", line)
        numbered = re.match(r"^(\d+)\. (.+)$", line)
        if bullet:
            flush()
            story.append(Paragraph(inline_markup(bullet.group(1)), styles["GuideBullet"], bulletText="-"))
            continue
        if numbered:
            flush()
            story.append(Paragraph(inline_markup(numbered.group(2)), styles["GuideBullet"], bulletText=numbered.group(1) + "."))
            continue
        paragraph.append(line)
    flush()
    return story


source_lines = SOURCE.read_text(encoding="utf-8").splitlines()
story = [
    Spacer(1, 1.35 * inch),
    Paragraph("TheoryCashing", styles["CoverTitle"]),
    Paragraph("User Guide", styles["CoverSubtitle"]),
    Spacer(1, 0.32 * inch),
    Paragraph(
        "Day-by-day household cash-flow forecasting in Microsoft Excel",
        styles["CoverSubtitle"],
    ),
    Spacer(1, 0.62 * inch),
    Paragraph(
        "When the bill is due, will the money actually be in the account?",
        styles["GuideQuote"],
    ),
    Spacer(1, 1.25 * inch),
    Paragraph("Formerly known as CashCast", styles["CoverSubtitle"]),
    Paragraph("Version 1.1", styles["CoverSubtitle"]),
    PageBreak(),
]
story.extend(parse_markdown(source_lines))

doc = SimpleDocTemplate(
    str(OUTPUT), pagesize=letter,
    rightMargin=0.72 * inch, leftMargin=0.72 * inch,
    topMargin=0.72 * inch, bottomMargin=0.68 * inch,
    title="TheoryCashing User Guide",
    author="TheoryCashing",
    subject="User guide for the TheoryCashing Excel cash-flow forecasting workbook",
)
doc.build(story, onFirstPage=header_footer, onLaterPages=header_footer)
print(OUTPUT)
