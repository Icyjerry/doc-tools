# Doc Tools (文档工具集)

A collection of Python utilities for building, formatting, and converting academic assignments and documents (DOCX and PDF). These scripts automate the creation of formatted course assignments, learning reflections, and multi-format document conversion.

## Scripts

| Script | Description |
|--------|-------------|
| `build_charging_pile_assignment.py` | 生成《小区充电桩安装难的基层治理与法律协调》DOCX文档 |
| `build_learning_reflection.py` | 生成《专题大课学习心得》DOCX + PDF文档 |
| `format_two_assignments_like_template.py` | 按模板格式批量处理两个作业文档 |
| `make_final_pdfs_from_format_docx.py` | 将格式化后的DOCX文档转换为最终PDF |
| `md_to_pdf_assignments.py` | 将Markdown格式的作业转换为PDF |

## Requirements

- Python 3.8+
- python-docx (DOCX generation and manipulation)
- reportlab (PDF generation)
- pandoc (for Markdown to PDF conversion, called via subprocess)

Install Python dependencies:

```bash
pip install python-docx reportlab
```

Install pandoc (macOS):

```bash
brew install pandoc
```

## Usage

Each script is standalone. Run them from the project directory:

```bash
python build_charging_pile_assignment.py
python build_learning_reflection.py
python format_two_assignments_like_template.py
python make_final_pdfs_from_format_docx.py
python md_to_pdf_assignments.py
```

**Note**: Paths in the scripts are hardcoded to absolute paths. Update them before running for your environment.

---

# 文档工具集

一组用于构建、格式化和转换学术作业及文档（DOCX和PDF）的Python工具。自动化创建格式化课程作业、学习心得和多格式文档转换。

## 脚本说明

| 脚本 | 说明 |
|------|------|
| `build_charging_pile_assignment.py` | 充电桩安装难的基层治理与法律协调 DOCX生成 |
| `build_learning_reflection.py` | 专题大课学习心得 DOCX + PDF生成 |
| `format_two_assignments_like_template.py` | 按模板批量格式化两个作业 |
| `make_final_pdfs_from_format_docx.py` | DOCX转最终PDF |
| `md_to_pdf_assignments.py` | Markdown转PDF |

## 环境要求

- Python 3.8+
- python-docx
- reportlab
- pandoc

```bash
pip install python-docx reportlab
brew install pandoc
```

## 使用

每个脚本独立运行，注意脚本中硬编码了绝对路径，使用前请更新。
