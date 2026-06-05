from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

doc = Document()
section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.8)
section.bottom_margin = Cm(2.6)
section.left_margin = Cm(2.8)
section.right_margin = Cm(2.6)

BODY_FONT = "宋体"
BODY_FONT_SIZE = 14
BODY_FIRST_LINE_INDENT = Pt(28)
SUBHEADING_FONT = "楷体_GB2312"
SUBHEADING_FONT_SIZE = 14
TOC_FONT = "宋体"
TOC_FONT_SIZE = 14

style = doc.styles["Normal"]
font = style.font
font.name = BODY_FONT
font.size = Pt(BODY_FONT_SIZE)
style.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
style.paragraph_format.line_spacing = 1.5
style.paragraph_format.first_line_indent = BODY_FIRST_LINE_INDENT


def set_run_style(run, font_name=BODY_FONT, font_size=BODY_FONT_SIZE, bold=False):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def add_cover_line(text, font_name="宋体", font_size=14, bold=False, alignment=WD_ALIGN_PARAGRAPH.CENTER):
    paragraph = doc.add_paragraph()
    paragraph.alignment = alignment
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(text)
    set_run_style(run, font_name, font_size, bold)
    return paragraph


def add_cover_meta_line(text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(142)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(text)
    set_run_style(run, "宋体", 12, False)
    return paragraph


def add_blank_lines(count):
    for _ in range(count):
        add_cover_line("", "宋体", 12, False)


def add_official_heading(text, level):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    if level == 1:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        run = paragraph.add_run(text)
        set_run_style(run, "黑体", 16, True)
    elif level == 2:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.first_line_indent = BODY_FIRST_LINE_INDENT
        run = paragraph.add_run(text)
        set_run_style(run, "黑体", 14, True)
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.first_line_indent = BODY_FIRST_LINE_INDENT
        run = paragraph.add_run(text)
        set_run_style(run, SUBHEADING_FONT, SUBHEADING_FONT_SIZE, False)
    return paragraph


def add_toc_title():
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Pt(0)
    run = paragraph.add_run("目    录")
    set_run_style(run, "黑体", 16, True)
    return paragraph


def set_toc_right_tab(paragraph, position_cm=15.5):
    p_pr = paragraph._p.get_or_add_pPr()
    tabs = p_pr.find(qn("w:tabs"))
    if tabs is None:
        tabs = OxmlElement("w:tabs")
        p_pr.append(tabs)
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:leader"), "dot")
    tab.set(qn("w:pos"), str(int(position_cm * 567)))
    tabs.append(tab)


def add_toc_line(text, page_num="1", indent=0):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.left_indent = Pt(indent)
    set_toc_right_tab(p)
    run = p.add_run(text)
    set_run_style(run, TOC_FONT, TOC_FONT_SIZE, False)
    tab = p.add_run("\t")
    set_run_style(tab, TOC_FONT, TOC_FONT_SIZE, False)
    pg = p.add_run(page_num)
    set_run_style(pg, TOC_FONT, TOC_FONT_SIZE, False)
    return p


# 第一封面
add_blank_lines(6)
add_cover_line("{{ project_name }}", "宋体", 26, True)
add_cover_line("地质灾害危险性评估报告", "宋体", 22, True)
add_blank_lines(10)
add_cover_line("{{ evaluator_unit }}", "宋体", 16, False)
add_cover_line("{{ date_str }}", "宋体", 16, False)

doc.add_page_break()

# 第二封面
add_blank_lines(4)
add_cover_line("{{ project_name }}", "宋体", 24, True)
add_cover_line("地质灾害危险性评估报告", "宋体", 20, True)
add_blank_lines(3)
for line in [
    "证书编号：{{ cert_no }}",
    "资质等级：{{ qual_level }}",
    "法人代表：{{ legal_rep }}",
    "总工程师：{{ chief_eng }}",
    "审 定 人：{{ reviewer_1 }}",
    "审 核 人：{{ reviewer_2 }}",
    "项目负责：{{ project_manager }}",
    "参与编写：{{ contributors }}",
]:
    add_cover_meta_line(line)
add_blank_lines(2)
add_cover_line("{{ evaluator_unit }}", "宋体", 16, False)
add_cover_line("{{ date_str }}", "宋体", 16, False)

doc.add_page_break()

add_toc_title()

add_toc_line('前言')
add_toc_line('一、任务由来', '1')
add_toc_line('二、评估目的、任务', '1')
add_toc_line('三、评估依据', '2')
add_toc_line('第一章  评估工作概述', '3')
add_toc_line('一、工程概况与征地范围', '3')
add_toc_line('二、以往工作程度', '3')
add_toc_line('三、工作方法及完成工作量', '3')
add_toc_line('四、评估范围与级别的确定', '3')
add_toc_line('五、评估的地质灾害类型', '3')
add_toc_line('第二章  地质环境条件', '3')
add_toc_line('一、区域地质背景', '3')
add_toc_line('二、气象、水文', '3')
add_toc_line('三、地形地貌', '3')
add_toc_line('四、地层岩性', '3')
add_toc_line('五、地质构造', '3')
add_toc_line('六、工程地质条件', '3')
add_toc_line('七、水文地质条件', '3')
add_toc_line('八、人类工程活动对地质环境的影响', '3')
add_toc_line('第三章  地质灾害危险性现状评估', '3')
add_toc_line('一、地质灾害类型特征', '3')
add_toc_line('二、地质灾害危险性现状', '3')
add_toc_line('三、现状评估结论', '3')
add_toc_line('第四章  地质灾害危险性预测评估', '3')
add_toc_line('一、工程建设引发地质灾害危险性预测评估', '3')
add_toc_line('二、建设工程遭受地质灾害危险性预测评估', '3')
add_toc_line('三、预测评估结论', '3')
add_toc_line('第五章  地质灾害危险性综合分区评估及防治措施', '3')
add_toc_line('一、地质灾害危险性综合评估原则与量化指标的确定', '3')
add_toc_line('二、地质灾害危险性综合分区评估', '3')
add_toc_line('三、建设场地适宜性', '3')
add_toc_line('四、防治措施', '3')
add_toc_line('第六章  结论与建议', '3')
add_toc_line('一、结论', '3')
add_toc_line('二、建议', '3')

doc.add_page_break()

# 前言
add_official_heading('前言', level=1)
add_official_heading('一、任务由来', level=2)
doc.add_paragraph('{{ background }}')

add_official_heading('二、评估目的、任务', level=2)
doc.add_paragraph('{{ purpose_task }}')

add_official_heading('三、评估依据', level=2)
doc.add_paragraph('{{ assessment_basis }}')

# 第一章
add_official_heading('第一章  评估工作概述', level=1)
add_official_heading('一、工程概况与征地范围', level=2)
doc.add_paragraph('{{ project_overview }}')

add_official_heading('二、以往工作程度', level=2)
doc.add_paragraph('{{ previous_work }}')

add_official_heading('三、工作方法及完成工作量', level=2)
doc.add_paragraph('{{ work_method }}')

add_official_heading('四、评估范围与级别的确定', level=2)
add_official_heading('（一）评估级别确定', level=3)
doc.add_paragraph('根据《地质灾害危险性评估规范》(GB/T 40112-2021) 附录A表A.1“建设项目重要性分类表”及正文第5章相关规定，建设项目重要性受工程规模、投资、受灾人口及可能造成的直接经济损失等因素控制。结合本项目的工程特性，确定本项目重要性等级为{{ project_level }}。')
doc.add_paragraph('同时，依据规范表2“地质环境条件复杂程度分类表”，评估区的地质环境复杂程度受地形地貌、地质构造、地层岩性、水文地质条件及破坏地质环境的人类工程活动等多因子控制。只要其中一项达到“复杂”级别，即综合判定为“复杂”。根据现场勘查与综合评判，确定本地质环境条件复杂程度为{{ geology_complexity }}。')
doc.add_paragraph('综合上述两大指标，对照规范表3“地质灾害危险性评估分级表”，确定本次地质灾害危险性评估级别为{{ eval_level }}。')
add_official_heading('（二）评估范围确定', level=3)
doc.add_paragraph('{{ assessment_scope }}')
add_official_heading('（三）评估期限', level=3)
doc.add_paragraph('本报告评估期限为工程建设期及运行期。')
doc.add_paragraph('{{ range_level_text }}')

add_official_heading('五、评估的地质灾害类型', level=2)
doc.add_paragraph('本次评估的地质灾害类型包括：{{ hazard_types }}。{{ hazard_types_desc }}')

# 第二章
add_official_heading('第二章  地质环境条件', level=1)
add_official_heading('一、区域地质背景', level=2)
doc.add_paragraph('{{ regional_geology }}')

add_official_heading('二、气象、水文', level=2)
doc.add_paragraph('{{ climate }}')

add_official_heading('三、地形地貌', level=2)
doc.add_paragraph('{{ topography }}')

add_official_heading('四、地层岩性', level=2)
doc.add_paragraph('{{ stratum_lithology }}')

add_official_heading('五、地质构造', level=2)
doc.add_paragraph('{{ geo_structure }}')

add_official_heading('六、工程地质条件', level=2)
doc.add_paragraph('{{ eng_geology }}')

add_official_heading('七、水文地质条件', level=2)
doc.add_paragraph('{{ hydrogeology }}')

add_official_heading('八、人类工程活动对地质环境的影响', level=2)
doc.add_paragraph('{{ human_activity }}')

# 第三章
add_official_heading('第三章  地质灾害危险性现状评估', level=1)
add_official_heading('一、地质灾害类型特征', level=2)
doc.add_paragraph('{{ present_feature }}')
add_official_heading('二、地质灾害危险性现状', level=2)
doc.add_paragraph('{{ present_status }}')
add_official_heading('三、现状评估结论', level=2)
doc.add_paragraph('{{ present_conclusion }}')

# 第四章
add_official_heading('第四章  地质灾害危险性预测评估', level=1)
add_official_heading('一、工程建设引发地质灾害危险性预测评估', level=2)
doc.add_paragraph('{{ predict_trigger }}')
add_official_heading('二、建设工程遭受地质灾害危险性预测评估', level=2)
doc.add_paragraph('{{ predict_suffer }}')
add_official_heading('三、预测评估结论', level=2)
doc.add_paragraph('{{ predict_conclusion }}')

# 第五章
add_official_heading('第五章  地质灾害危险性综合分区评估及防治措施', level=1)
add_official_heading('一、地质灾害危险性综合评估原则与量化指标的确定', level=2)
doc.add_paragraph('根据《地质灾害危险性评估规范》(GB/T 40112-2021) 要求，地质灾害危险性综合评估应遵循以下基本原则：')
doc.add_paragraph('（1）“区内相似，区间相异”原则：在同一个危险性分区内，地质环境条件、灾害发育程度和危险性应具有高度相似性；不同分区之间应具有明显的差异性。')
doc.add_paragraph('（2）“就高不就低”原则：当同一评估区内存在多种地质灾害，且其危险性级别不同时，该区综合危险性级别应按其中危险性最高的一级确定。')
doc.add_paragraph('（3）“定性与定量相结合”原则：在定性分析灾害形成机理和破坏模式的基础上，尽可能采用半定量或定量的评价指标（如灾害体体积、密度、发生概率等）进行综合判定。')
doc.add_paragraph('{{ zoning_principle }}')
add_official_heading('二、地质灾害危险性综合分区评估', level=2)
doc.add_paragraph('{{ zoning_eval }}')
add_official_heading('三、建设场地适宜性', level=2)
doc.add_paragraph('{{ suitability }}')
add_official_heading('四、防治措施', level=2)
doc.add_paragraph('{{ prevent_measures }}')

# 第六章
add_official_heading('第六章  结论与建议', level=1)
add_official_heading('一、结论', level=2)
doc.add_paragraph('{{ conclusion }}')
add_official_heading('二、建议', level=2)
doc.add_paragraph('{{ suggestion }}')

doc.save('report_template.docx')
print("Full replica template generated.")
