#!/usr/bin/env python3
"""Build a professional-literature translation DOCX in the JUST tourism attachment style."""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Dict, List

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from build_thesis_docx import CN_FONT, EN_FONT, HEITI, set_run_font  # noqa: E402


def load_json(path: Path) -> Dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def configure(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.0)
    section.gutter = Cm(0.5)
    normal = doc.styles["Normal"]
    normal.font.name = EN_FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1.35


def add_center(doc: Document, text: str, size: float, bold: bool = False, cn_font: str = CN_FONT) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.35
    r = p.add_run(text)
    set_run_font(r, size, bold, cn_font=cn_font)


def add_para(doc: Document, text: str, size: float = 12, bold: bool = False) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.first_line_indent = Cm(0.74)
    r = p.add_run(str(text))
    set_run_font(r, size, bold)


def add_cover(doc: Document, meta: Dict[str, str]) -> None:
    add_center(doc, "译 文", 18, True, HEITI)
    for label, key in [("学    院：", "college"), ("专    业：", "major"), ("学    号：", "student_id"), ("姓    名：", "student_name"), ("指导教师：", "advisor")]:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.35
        r = p.add_run(f"{label} {meta.get(key, '【待填】')}")
        set_run_font(r, 12)
    for _ in range(3):
        doc.add_paragraph()
    add_center(doc, "江 苏 科 技 大 学", 16, True, HEITI)
    add_center(doc, meta.get("date_numeric", "【年 月 日】"), 12)
    doc.add_page_break()


def build(data: Dict[str, Any], output: Path) -> None:
    doc = Document()
    configure(doc)
    add_cover(doc, data.get("metadata", {}))
    add_center(doc, data.get("paper_title_cn", "【译文题目】"), 16, True, HEITI)
    doc.add_paragraph()
    add_center(doc, data.get("authors", "【authors】"), 12, False, EN_FONT)
    doc.add_paragraph()
    add_center(doc, data.get("affiliation", "【作者单位】"), 10.5)
    doc.add_paragraph()
    add_para(doc, "摘要", 10.5, True)
    add_para(doc, data.get("abstract", "【摘要译文】"), 10.5)
    add_para(doc, data.get("keywords", "关键词：【关键词】"), 10.5)
    for para in data.get("body", []):
        add_para(doc, para, 12)
    if data.get("references"):
        p = doc.add_paragraph()
        r = p.add_run("参考文献")
        set_run_font(r, 10.5, True)
        for ref in data.get("references", []):
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.35
            r = p.add_run(str(ref))
            set_run_font(r, 10.5)
    doc.add_page_break()
    add_center(doc, "原文", 16, True, HEITI)
    add_para(doc, data.get("original_text_placeholder", "【原文置于译文后一起装订】"), 12)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    print(f"wrote {output}")


def main(argv: List[str]) -> int:
    if len(argv) != 3:
        print("usage: build_translation_docx.py input.json output.docx", file=sys.stderr)
        return 2
    build(load_json(Path(argv[1])), Path(argv[2]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
