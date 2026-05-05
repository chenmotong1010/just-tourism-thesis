#!/usr/bin/env python3
"""Create a DOCX bundle for JUST tourism thesis project documents (task/opening/midterm placeholders)."""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Dict, List

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from build_thesis_docx import (  # noqa: E402
    CN_FONT, EN_FONT, HEITI, add_body_paragraph, add_center_paragraph,
    add_label_value_table, add_unindented_paragraph, configure_styles,
    enable_mirror_margins, set_margins, set_run_font
)


def load_json(path: Path) -> Dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def add_page_title(doc: Document, title: str) -> None:
    add_center_paragraph(doc, title, size=16, bold=True, cn_font=HEITI)
    doc.add_paragraph()


def add_opening_report(doc: Document, data: Dict[str, Any]) -> None:
    meta = data.get("metadata", {})
    add_page_title(doc, "江苏科技大学毕业论文（设计）开题报告概述表")
    rows = [
        ("题目名称：", meta.get("title_cn", "【题目】")),
        ("学生姓名：", meta.get("student_name", "【学生姓名】")),
        ("专    业：", meta.get("major", "旅游管理")),
        ("学    号：", meta.get("student_id", "【学号】")),
    ]
    add_label_value_table(doc, rows, 3, 11)
    doc.add_paragraph()
    sections = [
        ("一、选题的目的和意义", "【根据论文第1章压缩生成：说明现实背景、研究问题、理论意义和实践意义。】"),
        ("二、国内外研究综述", "【概括国内外相关研究进展，最后指出不足与本文切入点。】"),
        ("三、研究内容、预计创新点和难点", "【列出研究对象、章节内容、创新点和可能难点。】"),
        ("四、研究思路与研究方法", "【写明文献研究、问卷、网络文本、GIS或访谈等方法及技术路线。】"),
        ("五、主要参考文献", "【列出核心参考文献，优先使用近五年和外文文献。】"),
        ("六、指导教师审批意见", "指导教师签章：__________\n年    月    日"),
    ]
    for heading, text in sections:
        add_unindented_paragraph(doc, heading, 12, True)
        for para in text.split("\n"):
            add_body_paragraph(doc, para)
    doc.add_page_break()


def add_midterm(doc: Document, data: Dict[str, Any]) -> None:
    meta = data.get("metadata", {})
    add_page_title(doc, "江苏科技大学毕业论文（设计）中期检查表")
    rows = [
        ("学生姓名", meta.get("student_name", "【学生姓名】")),
        ("学号", meta.get("student_id", "【学号】")),
        ("专业", meta.get("major", "旅游管理")),
        ("指导教师", meta.get("advisor", "【指导教师】")),
        ("课题名称", meta.get("title_cn", "【题目】")),
    ]
    add_label_value_table(doc, rows, 3, 11)
    doc.add_paragraph()
    prompts = [
        ("学生精力投入", "日平均工作时数：____    周平均工作时数：____"),
        ("已完成的主要内容", "【如实填写：完成选题、文献综述、理论基础、数据收集、初步框架等。】\n已完成的内容占总任务的 ____ %"),
        ("待完成的内容及存在的问题", "【如实填写：数据分析、对策建议、格式调整、参考文献核对等。】\n学生签字：__________    年    月    日"),
        ("导师意见", "教师签章：__________    年    月    日"),
    ]
    for heading, text in prompts:
        add_unindented_paragraph(doc, heading, 12, True)
        for para in text.split("\n"):
            add_body_paragraph(doc, para)
    doc.add_page_break()


def add_score_guidance(doc: Document) -> None:
    add_page_title(doc, "评分表关注点写作提示")
    points = [
        "指导教师评分关注工作态度、独立完成程度、综合运用知识能力、文本质量、外文资料阅读与翻译能力。",
        "评阅教师评分关注任务完成情况、基础理论与基本知识、分析解决问题能力、文本质量和外文资料能力。",
        "答辩评分关注论文工作汇报的清晰度、重点突出程度、图表使用，以及回答问题的准确性与逻辑性。",
        "总评成绩通常由指导教师评分、评阅教师评分和答辩成绩按比例合成。生成论文时应确保任务书、正文、图表、参考文献和译文之间一致。",
    ]
    for p in points:
        add_body_paragraph(doc, p)


def build(data: Dict[str, Any], output: Path) -> None:
    doc = Document()
    enable_mirror_margins(doc)
    configure_styles(doc)
    for section in doc.sections:
        set_margins(section)
    meta = data.get("metadata", {})
    add_center_paragraph(doc, "江苏科技大学", size=18, bold=True, cn_font=HEITI)
    add_center_paragraph(doc, "毕业论文（设计）文档资料", size=18, bold=True, cn_font=HEITI)
    doc.add_paragraph()
    add_body_paragraph(doc, f"学生：{meta.get('student_name', '【学生姓名】')}；学号：{meta.get('student_id', '【学号】')}；专业：{meta.get('major', '旅游管理')}。")
    add_body_paragraph(doc, f"论文题目：{meta.get('title_cn', '【题目】')}。")
    doc.add_page_break()
    add_opening_report(doc, data)
    add_midterm(doc, data)
    add_score_guidance(doc)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    print(f"wrote {output}")


def main(argv: List[str]) -> int:
    if len(argv) != 3:
        print("usage: make_project_docs.py input.json output.docx", file=sys.stderr)
        return 2
    build(load_json(Path(argv[1])), Path(argv[2]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
