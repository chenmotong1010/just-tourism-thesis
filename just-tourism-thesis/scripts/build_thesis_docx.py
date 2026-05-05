#!/usr/bin/env python3
"""Build a Jiangsu University of Science and Technology tourism-management thesis DOCX from JSON.

This generator creates a standards-oriented skeleton/manuscript. It does not invent data:
placeholders supplied in JSON remain visible. Open the DOCX in Word/WPS and update the TOC field
before final submission, then run check_thesis_compliance.py.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

CN_FONT = "宋体"
EN_FONT = "Times New Roman"
HEITI = "黑体"
HEADER_TEXT = "江苏科技大学本科毕业设计（论文）"


def load_json(path: Path) -> Dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def set_run_font(run, size_pt: Optional[float] = None, bold: Optional[bool] = None,
                 cn_font: str = CN_FONT, en_font: str = EN_FONT) -> None:
    run.font.name = en_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), cn_font)
    run._element.rPr.rFonts.set(qn("w:ascii"), en_font)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), en_font)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        run.bold = bold


def set_paragraph_font(paragraph, size_pt: float, bold: bool = False, cn_font: str = CN_FONT,
                       en_font: str = EN_FONT) -> None:
    for run in paragraph.runs:
        set_run_font(run, size_pt, bold, cn_font, en_font)


def set_cell_text(cell, text: str, size_pt: float = 12, bold: bool = False, align=WD_ALIGN_PARAGRAPH.CENTER) -> None:
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.text = ""
    r = p.add_run(str(text))
    set_run_font(r, size_pt, bold)


def set_margins(section) -> None:
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.0)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.5)
    section.header_distance = Cm(2.0)
    section.footer_distance = Cm(1.75)


def enable_mirror_margins(doc: Document) -> None:
    settings = doc.settings.element
    if settings.find(qn("w:mirrorMargins")) is None:
        settings.append(OxmlElement("w:mirrorMargins"))


def set_page_number_format(section, fmt: str = "decimal", start: int = 1) -> None:
    sectPr = section._sectPr
    pg_num = sectPr.find(qn("w:pgNumType"))
    if pg_num is None:
        pg_num = OxmlElement("w:pgNumType")
        sectPr.append(pg_num)
    pg_num.set(qn("w:fmt"), fmt)
    pg_num.set(qn("w:start"), str(start))


def add_field(run, instr: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = instr
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr_text)
    run._r.append(fld_separate)
    run._r.append(fld_end)


def add_page_number_footer(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""
    r = p.add_run()
    add_field(r, "PAGE")
    set_run_font(r, 10.5)


def add_header(section, text: str = HEADER_TEXT, with_line: bool = False) -> None:
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""
    r = p.add_run(text)
    set_run_font(r, 9)
    if with_line:
        p_pr = p._p.get_or_add_pPr()
        p_bdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "auto")
        p_bdr.append(bottom)
        p_pr.append(p_bdr)


def clear_header_footer(section) -> None:
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.header.paragraphs[0].text = ""
    section.footer.paragraphs[0].text = ""


def configure_styles(doc: Document) -> None:
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = EN_FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = Pt(20)

    for style_name in ["Heading 1", "Heading 2", "Heading 3", "Heading 4"]:
        style = styles[style_name]
        style.font.name = EN_FONT
        style._element.rPr.rFonts.set(qn("w:eastAsia"), HEITI)
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)

    styles["Heading 1"].font.size = Pt(15)  # 小三
    styles["Heading 2"].font.size = Pt(14)  # 四号
    styles["Heading 3"].font.size = Pt(12)  # 小四
    styles["Heading 4"].font.size = Pt(12)

    # Word/WPS built-in heading, hyperlink, and TOC styles may default to blue. Force black.
    for style in styles:
        if style.name.startswith("Heading") or style.style_id.startswith("Heading"):
            style.font.color.rgb = RGBColor(0, 0, 0)
    for style_name in ["Hyperlink", "FollowedHyperlink", "TOC 1", "TOC 2", "TOC 3", "TOC 4"]:
        if style_name in styles:
            styles[style_name].font.color.rgb = RGBColor(0, 0, 0)


def add_center_paragraph(doc: Document, text: str, size: float = 12, bold: bool = False,
                         cn_font: str = CN_FONT, spacing_after: float = 0) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = Pt(20)
    p.paragraph_format.space_after = Pt(spacing_after)
    r = p.add_run(text)
    set_run_font(r, size, bold, cn_font=cn_font)


def add_body_paragraph(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0.74)
    p.paragraph_format.line_spacing = Pt(20)
    r = p.add_run(str(text))
    set_run_font(r, 12)


def add_unindented_paragraph(doc: Document, text: str, size: float = 12, bold: bool = False) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(20)
    r = p.add_run(str(text))
    set_run_font(r, size, bold)


def add_label_value_table(doc: Document, rows: List[tuple[str, str]], width_label: float = 3.0,
                          width_value: float = 8.0) -> None:
    table = doc.add_table(rows=len(rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, (label, value) in enumerate(rows):
        table.cell(i, 0).width = Cm(width_label)
        table.cell(i, 1).width = Cm(width_value)
        set_cell_text(table.cell(i, 0), label, size_pt=12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text(table.cell(i, 1), value, size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)


def add_cover(doc: Document, meta: Dict[str, Any]) -> None:
    for _ in range(3):
        doc.add_paragraph()
    add_center_paragraph(doc, "江 苏 科 技 大 学", size=18, bold=True, cn_font=HEITI)
    doc.add_paragraph()
    add_center_paragraph(doc, "本 科 毕 业 设 计（论文）", size=22, bold=True, cn_font=HEITI)
    for _ in range(4):
        doc.add_paragraph()
    rows = [
        ("学    院", meta.get("college", "人文社科学院")),
        ("专    业", meta.get("major", "旅游管理")),
        ("学生姓名", meta.get("student_name", "【学生姓名】")),
        ("班级学号", meta.get("class_id") or meta.get("student_id", "【学号】")),
        ("指导教师", meta.get("advisor", "【指导教师】")),
    ]
    add_label_value_table(doc, rows)
    for _ in range(3):
        doc.add_paragraph()
    add_center_paragraph(doc, meta.get("date_cn") or meta.get("date_numeric", "【日期】"), size=12)
    doc.add_page_break()


def add_inner_title(doc: Document, meta: Dict[str, Any]) -> None:
    add_center_paragraph(doc, "江苏科技大学本科毕业论文", size=12)
    for _ in range(2):
        doc.add_paragraph()
    add_center_paragraph(doc, meta.get("title_cn", "【中文题目】"), size=18, bold=True, cn_font=HEITI)
    doc.add_paragraph()
    add_center_paragraph(doc, meta.get("title_en", "【english title】"), size=12, bold=True, cn_font=EN_FONT)
    for _ in range(4):
        doc.add_paragraph()
    add_center_paragraph(doc, f"学生姓名：{meta.get('student_name', '【学生姓名】')}", size=12)
    add_center_paragraph(doc, f"指导教师：{meta.get('advisor', '【指导教师】')}", size=12)
    for _ in range(3):
        doc.add_paragraph()
    add_center_paragraph(doc, "江苏科技大学", size=12)
    add_center_paragraph(doc, meta.get("date_cn") or meta.get("date_numeric", "【日期】"), size=12)
    doc.add_page_break()


def add_task_book(doc: Document, data: Dict[str, Any]) -> None:
    meta = data.get("metadata", {})
    tb = data.get("task_book", {})
    add_center_paragraph(doc, "江 苏 科 技 大 学", size=16, bold=True, cn_font=HEITI)
    doc.add_paragraph()
    add_center_paragraph(doc, "毕业论文（设计）任务书", size=20, bold=True, cn_font=HEITI)
    for _ in range(2):
        doc.add_paragraph()
    rows = [
        ("学院名称：", meta.get("college", "人文社科学院")),
        ("专    业：", meta.get("major", "旅游管理")),
        ("学生姓名：", meta.get("student_name", "【学生姓名】")),
        ("学    号：", meta.get("student_id", "【学号】")),
        ("指导教师：", meta.get("advisor", "【指导教师】")),
        ("职    称：", meta.get("advisor_title", "【职称】")),
    ]
    add_label_value_table(doc, rows, 3.5, 8.5)
    doc.add_paragraph()
    add_center_paragraph(doc, meta.get("date_numeric", "【年 月 日】"), size=12)
    doc.add_page_break()

    add_unindented_paragraph(doc, f"毕业论文（设计）题目：{meta.get('title_cn', '【中文题目】')}", 12, True)
    add_unindented_paragraph(doc, "一、毕业论文（设计）内容及要求（包括研究方向和对象、内容和目标、思路和方法、实践及创新要求）", 12, True)
    add_body_paragraph(doc, f"研究方向：{tb.get('research_direction', '旅游管理方向')}。")
    add_body_paragraph(doc, f"研究对象：{tb.get('research_object', '【研究对象】')}。")
    for item in tb.get("requirements", []):
        add_body_paragraph(doc, str(item))
    add_unindented_paragraph(doc, "二、完成后应交的作业（包括各种说明书、图纸等）", 12, True)
    for i, item in enumerate(tb.get("deliverables", []), 1):
        add_unindented_paragraph(doc, f"{i}. {item}")
    add_unindented_paragraph(doc, "三、完成日期及进度", 12, True)
    for item in tb.get("schedule", []):
        add_body_paragraph(doc, str(item))
    add_unindented_paragraph(doc, "四、主要参考资料（包括书刊名称、出版年月等）：", 12, True)
    refs = tb.get("main_references") or data.get("references", [])[:10]
    for ref in refs:
        add_unindented_paragraph(doc, str(ref), size=10.5)
    doc.add_paragraph()
    add_unindented_paragraph(doc, "系（教研室）主任签章：__________    年   月   日", 12)
    add_unindented_paragraph(doc, "学院主管领导签章：__________      年   月   日", 12)
    add_unindented_paragraph(doc, "注：1、如页面不够可加附页。2、以上一～四项由指导教师填写。", 10.5)
    doc.add_page_break()


def add_declarations(doc: Document, meta: Dict[str, Any]) -> None:
    add_center_paragraph(doc, "江苏科技大学学位论文原创性声明", size=15, bold=True, cn_font=HEITI)
    for _ in range(2):
        doc.add_paragraph()
    declaration = (
        "本人郑重声明：所呈交的学位论文，是本人在导师的指导下，独立进行研究工作所取得的成果。"
        "除文中已经注明引用的内容外，本论文不包含任何其他个人或集体已经发表或撰写过的作品成果。"
        "对本文的研究做出重要贡献的个人和集体，均已在文中以明确方式标明。"
        "本人完全意识到本声明的法律结果由本人承担。"
    )
    add_body_paragraph(doc, declaration)
    for _ in range(5):
        doc.add_paragraph()
    add_center_paragraph(doc, "学位论文作者签名（手签）：________________", size=12)
    add_center_paragraph(doc, "年    月    日", size=12)
    doc.add_page_break()

    add_center_paragraph(doc, "江苏科技大学学位论文版权使用授权书", size=15, bold=True, cn_font=HEITI)
    for _ in range(2):
        doc.add_paragraph()
    auth = (
        "本学位论文作者完全了解学校有关保留、使用学位论文的规定，同意学校保留并向国家有关部门或机构送交论文的复印件和电子版，"
        "允许论文被查阅和借阅。本人授权江苏科技大学可以将本学位论文的全部或部分内容编入有关数据库进行检索，"
        "可以采用影印、缩印或扫描等复制手段保存和汇编本学位论文。"
    )
    add_body_paragraph(doc, auth)
    add_unindented_paragraph(doc, "本学位论文属于：")
    checkbox = "☑" if meta.get("confidential") else "□"
    nonconf = "☑" if not meta.get("confidential") else "□"
    add_unindented_paragraph(doc, f"(1)保密{checkbox}，在____年解密后适用本授权书。")
    add_unindented_paragraph(doc, f"(2)不保密{nonconf}。")
    for _ in range(5):
        doc.add_paragraph()
    add_center_paragraph(doc, "学位论文作者签名（手签）：____________    指导教师签名（手签）：____________", size=12)
    add_center_paragraph(doc, "年    月    日                         年    月    日", size=12)


def add_abstracts(doc: Document, data: Dict[str, Any]) -> None:
    add_center_paragraph(doc, "摘    要", size=16, bold=True, cn_font=HEITI)
    doc.add_paragraph()
    for para in split_paragraphs(data.get("abstract_cn", "【中文摘要】")):
        add_body_paragraph(doc, para)
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(20)
    r = p.add_run("关键词：")
    set_run_font(r, 12, True, cn_font=HEITI)
    r2 = p.add_run("；".join(data.get("keywords_cn", [])))
    set_run_font(r2, 12)
    doc.add_page_break()

    add_center_paragraph(doc, "Abstract", size=16, bold=True, cn_font=EN_FONT)
    doc.add_paragraph()
    for para in split_paragraphs(data.get("abstract_en", "【english abstract】")):
        add_body_paragraph(doc, para)
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(20)
    r = p.add_run("Keywords: ")
    set_run_font(r, 12, True, cn_font=EN_FONT)
    r2 = p.add_run("; ".join(data.get("keywords_en", [])))
    set_run_font(r2, 12, cn_font=EN_FONT)
    doc.add_page_break()


def add_toc_field(doc: Document) -> None:
    add_center_paragraph(doc, "目    录", size=16, bold=True, cn_font=HEITI)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run()
    add_field(r, 'TOC \\o "1-3" \\h \\z \\u')
    set_run_font(r, 12)
    p2 = doc.add_paragraph("提示：在 Word/WPS 中右键更新目录域后删除本提示。")
    set_paragraph_font(p2, 10.5)


def split_paragraphs(text: str) -> List[str]:
    if isinstance(text, list):
        return [str(x) for x in text]
    return [p.strip() for p in str(text).split("\n") if p.strip()]


def add_heading_para(doc: Document, text: str, level: int) -> None:
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(18)
        r = p.add_run(text)
        set_run_font(r, 15, True, cn_font=HEITI)
    elif level == 2:
        p = doc.add_paragraph(style="Heading 2")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(12)
        r = p.add_run(text)
        set_run_font(r, 14, True, cn_font=HEITI)
    else:
        p = doc.add_paragraph(style="Heading 3")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(text)
        set_run_font(r, 12, True, cn_font=HEITI)


def add_caption(doc: Document, text: str, above: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = Pt(18)
    r = p.add_run(text)
    set_run_font(r, 10.5)


def add_table_block(doc: Document, block: Dict[str, Any], chapter_no: int, table_counter: int) -> int:
    title = block.get("table_title", "表题")
    caption = f"表 {chapter_no}.{table_counter} {title}"
    add_caption(doc, caption, above=True)
    headers = block.get("headers", [])
    rows = block.get("rows", [])
    cols = max(len(headers), max((len(r) for r in rows), default=0), 1)
    table = doc.add_table(rows=1 + len(rows), cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for j in range(cols):
        set_cell_text(table.cell(0, j), headers[j] if j < len(headers) else "", size_pt=10.5, bold=True)
    for i, row in enumerate(rows, 1):
        for j in range(cols):
            set_cell_text(table.cell(i, j), row[j] if j < len(row) else "", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    return table_counter + 1


def add_figure_block(doc: Document, block: Dict[str, Any], chapter_no: int, figure_counter: int) -> int:
    note = block.get("note", "此处插入图片")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(f"【{note}】")
    set_run_font(r, 10.5)
    title = block.get("figure_title", "图题")
    add_caption(doc, f"图 {chapter_no}.{figure_counter} {title}")
    return figure_counter + 1


def add_blocks(doc: Document, blocks: Iterable[Any], chapter_no: int, counters: Dict[str, int]) -> None:
    for block in blocks:
        if isinstance(block, dict):
            if "table_title" in block:
                counters["table"] = add_table_block(doc, block, chapter_no, counters["table"])
            elif "figure_title" in block:
                counters["figure"] = add_figure_block(doc, block, chapter_no, counters["figure"])
            elif "text" in block:
                add_body_paragraph(doc, str(block["text"]))
            else:
                add_body_paragraph(doc, str(block))
        else:
            add_body_paragraph(doc, str(block))


def add_chapters(doc: Document, data: Dict[str, Any]) -> None:
    chapters = data.get("chapters", [])
    for c_idx, chapter in enumerate(chapters, 1):
        if c_idx > 1:
            doc.add_page_break()
        add_heading_para(doc, f"第 {c_idx} 章 {chapter.get('title', '【章标题】')}", 1)
        counters = {"table": 1, "figure": 1}
        if chapter.get("paragraphs"):
            add_blocks(doc, chapter["paragraphs"], c_idx, counters)
        for s_idx, sec in enumerate(chapter.get("sections", []), 1):
            add_heading_para(doc, f"{c_idx}.{s_idx} {sec.get('title', '【节标题】')}", 2)
            if sec.get("paragraphs"):
                add_blocks(doc, sec["paragraphs"], c_idx, counters)
            for sub_idx, sub in enumerate(sec.get("subsections", []), 1):
                add_heading_para(doc, f"{c_idx}.{s_idx}.{sub_idx} {sub.get('title', '【条标题】')}", 3)
                add_blocks(doc, sub.get("paragraphs", []), c_idx, counters)


def add_references(doc: Document, references: List[str]) -> None:
    doc.add_page_break()
    add_center_paragraph(doc, "参考文献", size=15, bold=True, cn_font=HEITI)
    for ref in references:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = Pt(18)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0)
        r = p.add_run(str(ref))
        set_run_font(r, 10.5)


def add_ack_appendix(doc: Document, data: Dict[str, Any]) -> None:
    doc.add_page_break()
    add_center_paragraph(doc, "致谢", size=15, bold=True, cn_font=HEITI)
    for para in split_paragraphs(data.get("acknowledgement", "【致谢】")):
        add_body_paragraph(doc, para)
    appendices = data.get("appendices", [])
    if appendices:
        doc.add_page_break()
        add_center_paragraph(doc, "附录", size=15, bold=True, cn_font=HEITI)
        for idx, appendix in enumerate(appendices, 1):
            add_heading_para(doc, f"附录 {idx} {appendix.get('title', '')}".strip(), 2)
            add_blocks(doc, appendix.get("paragraphs", []), idx, {"table": 1, "figure": 1})


def build_docx(data: Dict[str, Any], output: Path) -> None:
    doc = Document()
    enable_mirror_margins(doc)
    configure_styles(doc)
    for section in doc.sections:
        set_margins(section)
        clear_header_footer(section)

    meta = data.get("metadata", {})
    add_cover(doc, meta)
    add_inner_title(doc, meta)
    add_task_book(doc, data)
    add_declarations(doc, meta)

    # Roman-numbered preface section.
    preface = doc.add_section(WD_SECTION.NEW_PAGE)
    set_margins(preface)
    add_header(preface, HEADER_TEXT, with_line=True)
    add_page_number_footer(preface)
    set_page_number_format(preface, "upperRoman", 1)
    add_abstracts(doc, data)
    add_toc_field(doc)

    # Decimal-numbered body section.
    body = doc.add_section(WD_SECTION.NEW_PAGE)
    set_margins(body)
    add_header(body, HEADER_TEXT, with_line=True)
    add_page_number_footer(body)
    set_page_number_format(body, "decimal", 1)
    add_chapters(doc, data)
    add_references(doc, data.get("references", []))
    add_ack_appendix(doc, data)

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))


def main(argv: List[str]) -> int:
    if len(argv) != 3:
        print("usage: build_thesis_docx.py input.json output.docx", file=sys.stderr)
        return 2
    data = load_json(Path(argv[1]))
    build_docx(data, Path(argv[2]))
    print(f"wrote {argv[2]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
