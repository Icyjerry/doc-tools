from pathlib import Path
import re
import subprocess

from docx import Document


ROOT = Path("/Users/jerrysmac/Documents/New project")
DOCX_FILES = [
    ROOT / "专题大课学习心得_格式版.docx",
    ROOT / "小区充电桩安装难的基层治理与法律协调_格式版.docx",
]


def esc_latex(text: str) -> str:
    replacements = {
        "\\": r"\textbackslash{}",
        "&": r"\&",
        "%": r"\%",
        "$": r"\$",
        "#": r"\#",
        "_": r"\_",
        "{": r"\{",
        "}": r"\}",
        "~": r"\textasciitilde{}",
        "^": r"\textasciicircum{}",
    }
    return "".join(replacements.get(ch, ch) for ch in text)


def classify(text: str) -> str:
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return "h1"
    if re.match(r"^（[一二三四五六七八九十]+）", text):
        return "h2"
    if re.match(r"^\d+[.．、]", text):
        return "h3"
    if text == "参考资料":
        return "h1"
    return "p"


def docx_to_md(docx_path: Path) -> Path:
    doc = Document(docx_path)
    texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    title = texts[0]
    author = texts[1] if len(texts) > 1 else ""

    lines = [
        "---",
        "documentclass: article",
        "geometry: top=2.54cm,bottom=2.54cm,left=3.18cm,right=3.18cm",
        "fontsize: 12pt",
        "linestretch: 1.5",
        "mainfont: Times New Roman",
        "CJKmainfont: Songti SC",
        "header-includes:",
        "  - \\usepackage{xeCJK}",
        "  - \\setCJKmainfont{Songti SC}",
        "  - \\setCJKsansfont{Songti SC}",
        "  - \\usepackage{indentfirst}",
        "  - \\setlength{\\parindent}{2em}",
        "  - \\setlength{\\parskip}{0pt}",
        "---",
        "",
        r"\begin{center}",
        r"{\bfseries\Large " + esc_latex(title) + r"}\\",
        r"{\normalsize " + esc_latex(author) + r"}",
        r"\end{center}",
        "",
    ]

    for text in texts[2:]:
        if text.startswith("摘要："):
            lines.append(r"\noindent{\bfseries 摘要：}" + esc_latex(text[len("摘要：") :]))
        elif text.startswith("关键词"):
            lines.append(r"\noindent{\bfseries 关键词}" + esc_latex(text[len("关键词") :]))
        else:
            kind = classify(text)
            if kind == "h1":
                lines.append(r"\noindent{\bfseries\large " + esc_latex(text) + r"}\par")
            elif kind == "h2":
                lines.append(r"\noindent{\bfseries " + esc_latex(text) + r"}\par")
            elif kind == "h3":
                lines.append(r"\noindent{\bfseries " + esc_latex(text) + r"}\par")
            else:
                lines.append(text)
        lines.append("")

    md_path = docx_path.with_suffix(".md")
    md_path.write_text("\n".join(lines), encoding="utf-8")
    return md_path


def md_to_pdf(md_path: Path) -> Path:
    pdf_path = md_path.with_suffix(".pdf")
    subprocess.run(
        [
            "pandoc",
            str(md_path),
            "-o",
            str(pdf_path),
            "--pdf-engine=xelatex",
        ],
        check=True,
        cwd=str(ROOT),
    )
    return pdf_path


def main():
    for docx in DOCX_FILES:
        md = docx_to_md(docx)
        pdf = md_to_pdf(md)
        print(md)
        print(pdf)


if __name__ == "__main__":
    main()
