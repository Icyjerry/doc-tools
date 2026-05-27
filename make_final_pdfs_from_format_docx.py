from html import escape
from pathlib import Path
import re

from docx import Document
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


ROOT = Path("/Users/jerrysmac/Documents/New project")
FILES = [
    ROOT / "专题大课学习心得_格式版.docx",
    ROOT / "小区充电桩安装难的基层治理与法律协调_格式版.docx",
]


def register_fonts():
    pdfmetrics.registerFont(
        TTFont("Songti", "/System/Library/Fonts/Supplemental/Songti.ttc", subfontIndex=0)
    )
    pdfmetrics.registerFont(
        TTFont("Heiti", "/System/Library/Fonts/STHeiti Medium.ttc", subfontIndex=0)
    )
    pdfmetrics.registerFont(
        TTFont("Kaiti", "/System/Library/Fonts/Supplemental/NotoSansKaithi-Regular.ttf")
    )


def classify(text):
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return "h1"
    if re.match(r"^（[一二三四五六七八九十]+）", text):
        return "h2"
    if re.match(r"^\d+[.．、]", text):
        return "h3"
    if text == "参考资料":
        return "h1"
    return "body"


def build_pdf(docx_path: Path):
    doc = Document(docx_path)
    texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    pdf_path = docx_path.with_suffix(".pdf")

    styles = {
        "title": ParagraphStyle(
            "title",
            fontName="Songti",
            fontSize=16,
            leading=21,
            alignment=TA_CENTER,
            spaceAfter=2,
            wordWrap="CJK",
        ),
        "author": ParagraphStyle(
            "author",
            fontName="Songti",
            fontSize=15,
            leading=20,
            alignment=TA_CENTER,
            spaceAfter=22,
            wordWrap="CJK",
        ),
        "abstract": ParagraphStyle(
            "abstract",
            fontName="Songti",
            fontSize=12,
            leading=18,
            firstLineIndent=24,
            alignment=TA_JUSTIFY,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "body": ParagraphStyle(
            "body",
            fontName="Songti",
            fontSize=12,
            leading=18,
            firstLineIndent=24,
            alignment=TA_JUSTIFY,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "h1": ParagraphStyle(
            "h1",
            fontName="Heiti",
            fontSize=14,
            leading=21,
            alignment=TA_LEFT,
            spaceBefore=2,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "h2": ParagraphStyle(
            "h2",
            fontName="Heiti",
            fontSize=13,
            leading=19.5,
            alignment=TA_LEFT,
            spaceBefore=0,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "h3": ParagraphStyle(
            "h3",
            fontName="Heiti",
            fontSize=12,
            leading=18,
            alignment=TA_LEFT,
            spaceBefore=0,
            spaceAfter=0,
            wordWrap="CJK",
        ),
    }

    story = []
    if texts:
        story.append(Paragraph(escape(texts[0]), styles["title"]))
    if len(texts) > 1:
        story.append(Paragraph(escape(texts[1]), styles["author"]))

    for text in texts[2:]:
        safe = escape(text)
        if text.startswith("摘要："):
            body = escape(text[len("摘要：") :])
            story.append(
                Paragraph(
                    '<font name="Heiti">摘要：</font><font name="Songti">%s</font>' % body,
                    styles["abstract"],
                )
            )
        elif text.startswith("关键词"):
            body = escape(text[len("关键词") :])
            story.append(
                Paragraph(
                    '<font name="Heiti">关键词</font><font name="Songti">%s</font>' % body,
                    styles["abstract"],
                )
            )
        else:
            kind = classify(text)
            story.append(Paragraph(safe, styles[kind]))

    story.append(Spacer(1, 1))
    pdf = SimpleDocTemplate(
        str(pdf_path),
        pagesize=A4,
        leftMargin=1.25 * inch,
        rightMargin=1.25 * inch,
        topMargin=1 * inch,
        bottomMargin=1 * inch,
        title=texts[0] if texts else docx_path.stem,
    )
    pdf.build(story)
    print(pdf_path)


def main():
    register_fonts()
    for path in FILES:
        build_pdf(path)


if __name__ == "__main__":
    main()
