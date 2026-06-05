from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


BASE_DIR = Path(__file__).resolve().parent
FILE_MAPPINGS = [
    ("系统介绍与用户填写信息清单.md", "系统介绍与用户填写信息清单.docx"),
    ("客户版_系统介绍与填报说明.md", "客户版_系统介绍与填报说明.docx"),
    ("客户版_填写信息清单.md", "客户版_填写信息清单.docx"),
]


def set_run_font(run, font_name="宋体", size=12, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size)
    run.bold = bold


def configure_document(doc):
    section = doc.sections[0]
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)

    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    style.font.size = Pt(12)


def add_title(doc, text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(12)
    run = paragraph.add_run(text)
    set_run_font(run, font_name="黑体", size=18, bold=True)


def add_heading(doc, text, level):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE

    if level == 2:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(text)
        set_run_font(run, font_name="黑体", size=16, bold=True)
    elif level == 3:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(text)
        set_run_font(run, font_name="黑体", size=14, bold=True)
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(text)
        set_run_font(run, font_name="宋体", size=12, bold=True)


def add_paragraph(doc, text, is_quote=False):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0.74)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)

    if is_quote:
        paragraph.paragraph_format.left_indent = Cm(0.74)
        paragraph.paragraph_format.right_indent = Cm(0.74)

    run = paragraph.add_run(text)
    set_run_font(run, font_name="宋体", size=12, bold=False)


def add_bullet(doc, text):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.left_indent = Cm(0.74)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(f"• {text}")
    set_run_font(run, font_name="宋体", size=12, bold=False)


def build_doc(source_md: Path, output_docx: Path):
    if not source_md.exists():
        raise FileNotFoundError(f"未找到源文件：{source_md}")

    lines = source_md.read_text(encoding="utf-8").splitlines()
    doc = Document()
    configure_document(doc)

    in_quote = False

    for raw_line in lines:
        line = raw_line.strip()

        if not line:
            in_quote = False
            continue

        if line.startswith("# "):
            add_title(doc, line[2:].strip())
            continue

        if line.startswith("## "):
            add_heading(doc, line[3:].strip(), 2)
            continue

        if line.startswith("### "):
            add_heading(doc, line[4:].strip(), 3)
            continue

        if line.startswith("#### "):
            add_heading(doc, line[5:].strip(), 4)
            continue

        if line.startswith("> "):
            in_quote = True
            add_paragraph(doc, line[2:].strip(), is_quote=True)
            continue

        if line.startswith("- "):
            add_bullet(doc, line[2:].strip())
            continue

        add_paragraph(doc, line, is_quote=in_quote)

    doc.save(output_docx)


if __name__ == "__main__":
    generated_files = []
    for source_name, output_name in FILE_MAPPINGS:
        source_md = BASE_DIR / source_name
        output_docx = BASE_DIR / output_name
        build_doc(source_md, output_docx)
        generated_files.append(str(output_docx))

    for path in generated_files:
        print(path)
