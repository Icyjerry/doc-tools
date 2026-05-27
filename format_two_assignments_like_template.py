from pathlib import Path
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path("/Users/jerrysmac/Documents/New project")
AUTHOR = "胡家瑞 25300270086"

DOCS = [
    {
        "input": ROOT / "专题大课学习心得.docx",
        "output": ROOT / "专题大课学习心得_格式版.docx",
        "title": "在创造、传承与求真的坐标中理解青年责任",
        "abstract": (
            "本文结合专题大课中关于中国品牌建设、学术传承、统计思维与法治责任的内容，"
            "从复旦大学法学专业学生的学习经验出发，讨论青年学生如何把课堂中的宏观议题放回自己的专业训练和日常判断中。"
            "文章认为，质量创新、证据意识、规则意识和公共关怀不是抽象概念，而是青年理解时代责任时需要反复练习的能力。"
        ),
        "keywords": "专题大课 青年责任 法学专业 品牌强国 数据治理",
    },
    {
        "input": ROOT / "小区充电桩安装难的基层治理与法律协调.docx",
        "output": ROOT / "小区充电桩安装难的基层治理与法律协调_格式版.docx",
        "title": "小区充电桩安装难的基层治理与法律协调",
        "abstract": (
            "本文以小区充电桩安装难为切入点，结合基层治理、民法典业主自治、物业服务责任和绿色发展政策，"
            "分析充电桩进小区过程中权利边界不清、安全风险证明不足、物业责任焦虑和协商机制不畅等问题。"
            "文章在小班讨论和生活观察基础上，提出面向社区调研、法律风险清单、申请材料模板和协商流程设计的社会实践方案。"
        ),
        "keywords": "充电桩 基层治理 业主自治 物业服务 法治协调",
    },
]


def set_run_font(run, font_name="宋体", size=12, bold=None, color="000000"):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run._element.rPr.rFonts.set(qn("w:ascii"), font_name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), font_name)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.font.bold = bold


def set_style_font(style, font_name="宋体", size=12, bold=None):
    style.font.name = font_name
    style._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold


def para_format(p, first_indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p.alignment = align
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if first_indent:
        p.paragraph_format.first_line_indent = Pt(24)
    else:
        p.paragraph_format.first_line_indent = Pt(0)


def get_source_blocks(path: Path):
    doc = Document(path)
    texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if len(texts) >= 2 and texts[1] in {"专题大课学习心得", "基于复旦法学专业视角的现实问题分析与社会实践方案设想"}:
        texts = texts[2:]
    elif texts:
        texts = texts[1:]
    return texts


def add_mixed_label_para(doc, label, text):
    p = doc.add_paragraph()
    para_format(p, first_indent=True)
    r = p.add_run(label)
    set_run_font(r, "黑体", 12)
    r = p.add_run(text)
    set_run_font(r, "仿宋", 12)


def add_body_para(doc, text):
    p = doc.add_paragraph(style="Body Text")
    para_format(p, first_indent=True)
    r = p.add_run(text)
    set_run_font(r, "宋体", 12)


def add_small_heading(doc, text):
    p = doc.add_paragraph(style="Body Text")
    para_format(p, first_indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    for part in [text]:
        r = p.add_run(part)
        set_run_font(r, "黑体", 12)


def classify_heading(text):
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return 1
    if re.match(r"^（[一二三四五六七八九十]+）", text):
        return 2
    if re.match(r"^\d+[.．、]", text):
        return 3
    return 0


def build_one(spec):
    source_blocks = get_source_blocks(spec["input"])

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1.25)
    section.right_margin = Inches(1.25)
    section.header_distance = Cm(0.59)
    section.footer_distance = Cm(0.69)

    set_style_font(doc.styles["Normal"], "宋体", 12)
    doc.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.styles["Normal"].paragraph_format.line_spacing = 1.5
    set_style_font(doc.styles["Body Text"], "宋体", 12)
    doc.styles["Body Text"].paragraph_format.line_spacing = 1.5
    set_style_font(doc.styles["Heading 1"], "Times New Roman", 16)
    doc.styles["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.styles["Heading 1"].paragraph_format.line_spacing = 1.5
    doc.styles["Heading 1"].paragraph_format.space_before = Pt(0)
    doc.styles["Heading 1"].paragraph_format.space_after = Pt(0)
    set_style_font(doc.styles["Heading 2"], "Times New Roman", 14)
    doc.styles["Heading 2"].paragraph_format.line_spacing = 1.5
    doc.styles["Heading 2"].paragraph_format.space_before = Pt(0)
    doc.styles["Heading 2"].paragraph_format.space_after = Pt(0)
    set_style_font(doc.styles["Heading 3"], "Times New Roman", 12)
    doc.styles["Heading 3"].paragraph_format.line_spacing = 1.5
    doc.styles["Heading 3"].paragraph_format.space_before = Pt(0)
    doc.styles["Heading 3"].paragraph_format.space_after = Pt(0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(spec["title"])
    set_run_font(r, "方正公文小标宋", 16)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(AUTHOR)
    set_run_font(r, "楷体", 15)

    doc.add_paragraph()
    add_mixed_label_para(doc, "摘要：", spec["abstract"])
    add_mixed_label_para(doc, "关键词", " " + spec["keywords"])

    for text in source_blocks:
        level = classify_heading(text)
        if level == 1:
            p = doc.add_paragraph(style="Heading 1")
            para_format(p, first_indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
            r = p.add_run(text)
            set_run_font(r, "Times New Roman", 16)
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        elif level == 2:
            p = doc.add_paragraph(style="Heading 2")
            para_format(p, first_indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
            r = p.add_run(text)
            set_run_font(r, "Times New Roman", 14)
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        elif level == 3:
            p = doc.add_paragraph(style="Heading 3")
            para_format(p, first_indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
            r = p.add_run(text)
            set_run_font(r, "Times New Roman", 12)
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        elif text == "参考资料":
            p = doc.add_paragraph(style="Heading 1")
            para_format(p, first_indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
            r = p.add_run(text)
            set_run_font(r, "Times New Roman", 16)
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        else:
            add_body_para(doc, text)

    doc.save(spec["output"])
    print(spec["output"])


def main():
    for spec in DOCS:
        build_one(spec)


if __name__ == "__main__":
    main()
