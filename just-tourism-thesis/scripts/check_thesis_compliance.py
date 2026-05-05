#!/usr/bin/env python3
"""Lightweight compliance audit for JUST tourism-management thesis DOCX/TXT files."""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

REQUIRED_SECTIONS = ["摘", "Abstract", "目录", "第 1 章", "参考文献", "致谢"]


def extract_docx_text(path: Path) -> Tuple[str, List[str]]:
    if Document is None:
        raise RuntimeError("python-docx is required for docx extraction")
    doc = Document(str(path))
    paras: List[str] = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t:
            paras.append(t)
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                paras.append(" | ".join(cells))
    return "\n".join(paras), paras


def extract_text(path: Path) -> Tuple[str, List[str]]:
    if path.suffix.lower() == ".docx":
        return extract_docx_text(path)
    text = path.read_text(encoding="utf-8", errors="ignore")
    return text, [line.strip() for line in text.splitlines() if line.strip()]


def chinese_char_count(text: str) -> int:
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def effective_word_count(text: str) -> int:
    """Approximate Word/WPS-style effective count: CJK characters + Latin word tokens."""
    cjk = chinese_char_count(text)
    latin_words = len(re.findall(r"[A-Za-z]+(?:[-’']?[A-Za-z]+)*", text))
    numbers = len(re.findall(r"(?<!\w)\d+(?:\.\d+)?(?!\w)", text))
    return cjk + latin_words + numbers


def section_between(text: str, start_pat: str, end_pats: List[str]) -> str:
    m = re.search(start_pat, text, re.S)
    if not m:
        return ""
    start = m.end()
    end = len(text)
    for pat in end_pats:
        n = re.search(pat, text[start:], re.S)
        if n:
            end = min(end, start + n.start())
    return text[start:end]


def references_from_text(text: str) -> List[str]:
    ref_block = section_between(text, r"参考文献", [r"\n致谢", r"\n附录"])
    refs = []
    for line in ref_block.splitlines():
        line = line.strip()
        if re.match(r"^\[\s*\d+\s*\]", line):
            refs.append(line)
    if not refs:
        refs = re.findall(r"\[\s*\d+\s*\][^\n]+", ref_block)
    return refs


def extract_years(ref: str) -> List[int]:
    years = []
    for y in re.findall(r"(?<!\d)(19\d{2}|20\d{2})(?!\d)", ref):
        yy = int(y)
        if 1900 <= yy <= dt.datetime.now().year + 1:
            years.append(yy)
    return years


def looks_foreign(ref: str) -> bool:
    latin = len(re.findall(r"[A-Za-z]", ref))
    cjk = len(re.findall(r"[\u4e00-\u9fff]", ref))
    return latin >= 25 and latin > cjk


def citation_numbers(text: str) -> List[int]:
    nums: List[int] = []
    for group in re.findall(r"\[(\d+(?:\s*[，,、~\-]\s*\d+)*)\]", text):
        for n in re.findall(r"\d+", group):
            nums.append(int(n))
    return nums


def heading_lines(paras: List[str]) -> List[str]:
    heads = []
    for p in paras:
        if re.match(r"^(第\s*\d+\s*章|\d+\.\d+(?:\.\d+){0,2}\s+)", p):
            heads.append(p)
    return heads


def audit(text: str, paras: List[str]) -> Dict[str, object]:
    now = dt.datetime.now().year
    results: Dict[str, object] = {"checks": [], "metrics": {}, "warnings": [], "critical": []}

    def check(name: str, ok: bool, detail: str, critical: bool = False) -> None:
        status = "pass" if ok else "fail"
        results["checks"].append({"name": name, "status": status, "detail": detail})
        if not ok:
            (results["critical"] if critical else results["warnings"]).append(f"{name}: {detail}")

    required_ok = all(sec in text for sec in REQUIRED_SECTIONS)
    check("required_structure", required_ok, "应包含摘要、abstract、目录、第1章、参考文献、致谢", critical=True)

    countable = section_between(text, r"摘\s*要", [r"\n致谢", r"\n附录"])
    countable_words = effective_word_count(countable)
    results["metrics"]["countable_effective_words_abstract_to_references"] = countable_words
    check("tourism_word_count_abstract_to_references", countable_words >= 12000, f"摘要至参考文献有效字数约 {countable_words}，旅游管理专业要求 12000 字以上", critical=True)

    body = section_between(text, r"第\s*1\s*章", [r"\n参考文献"])
    body_count = chinese_char_count(body)
    results["metrics"]["body_chinese_characters"] = body_count

    abstract_cn = section_between(text, r"摘\s*要", [r"关键词", r"Abstract"])
    abs_count = chinese_char_count(abstract_cn)
    results["metrics"]["abstract_cn_chinese_characters"] = abs_count
    check("abstract_length", abs_count >= 300, f"中文摘要中文字符约 {abs_count}，规范要求不少于 300", critical=True)
    check("abstract_no_citations", not re.search(r"\[\d+\]", abstract_cn), "摘要中不应出现引用编号", critical=False)

    kw_match = re.search(r"关键词[:：]\s*([^\n]+)", text)
    kw_count = 0
    if kw_match:
        kw_text = kw_match.group(1)
        kw_count = len([x for x in re.split(r"[;；,，、\s]+", kw_text) if x])
    results["metrics"]["keywords_cn_count"] = kw_count
    check("keywords_count", 3 <= kw_count <= 6, f"中文关键词识别为 {kw_count} 个，建议 3-5 个，最多 6 个", critical=False)

    refs = references_from_text(text)
    results["metrics"]["references_count"] = len(refs)
    check("references_minimum", len(refs) >= 20, f"识别到 {len(refs)} 条参考文献，论文类不少于 20 条", critical=True)

    foreign_count = sum(looks_foreign(r) for r in refs)
    results["metrics"]["foreign_references_count"] = foreign_count
    check("foreign_references", foreign_count >= 1, f"识别到外文参考文献 {foreign_count} 条，一般应有外文文献", critical=False)

    recent5 = 0
    recent2 = 0
    for ref in refs:
        years = extract_years(ref)
        if any(y >= now - 4 for y in years):
            recent5 += 1
        if any(y >= now - 1 for y in years):
            recent2 += 1
    results["metrics"]["references_recent_5_years"] = recent5
    results["metrics"]["references_recent_2_years"] = recent2
    required_recent5 = max(1, (len(refs) + 2) // 3) if refs else 0
    check("recent_5_year_references", recent5 >= required_recent5, f"近五年文献 {recent5} 条，建议不少于总数 1/3（当前需约 {required_recent5} 条）", critical=False)
    check("recent_2_year_references", recent2 >= 1, f"近两年文献 {recent2} 条，应尽量包含近两年文献", critical=False)

    cit_nums = citation_numbers(body)
    unique_cits = sorted(set(cit_nums))
    results["metrics"]["unique_in_text_citations"] = len(unique_cits)
    check("in_text_citations_present", len(unique_cits) > 0, "正文应使用顺序编码制文内引用", critical=True)
    if refs and unique_cits:
        max_ref = len(refs)
        out_of_range = [n for n in unique_cits if n > max_ref]
        check("citation_reference_range", not out_of_range, f"超出参考文献范围的引用编号：{out_of_range[:10]}", critical=True)

    heads = heading_lines(paras)
    cited_heads = [h for h in heads if re.search(r"\[\d+\]", h)]
    check("no_citations_in_headings", not cited_heads, f"标题中不应含引用编号：{cited_heads[:3]}", critical=False)

    chapters = [int(x) for x in re.findall(r"第\s*(\d+)\s*章", text)]
    if chapters:
        expected = list(range(1, max(chapters) + 1))
        check("chapter_sequence", sorted(set(chapters)) == expected, f"识别章号 {sorted(set(chapters))}，应连续", critical=True)
    else:
        check("chapter_sequence", False, "未识别到第 x 章标题", critical=True)

    table_caps = re.findall(r"表\s*\d+\.\d+\s+[^\n]+", text)
    fig_caps = re.findall(r"图\s*\d+\.\d+\s+[^\n]+", text)
    results["metrics"]["table_captions"] = len(table_caps)
    results["metrics"]["figure_captions"] = len(fig_caps)

    placeholders = re.findall(r"【[^】]+】|待用户提供|待填充|示例，不可作为定稿数据", text)
    results["metrics"]["visible_placeholders"] = len(placeholders)
    check("no_visible_placeholders", len(placeholders) == 0, f"存在 {len(placeholders)} 处占位/待填充提示", critical=False)

    title_line = next((p for p in paras if len(p) > 5 and "研究" in p and "第" not in p and "参考文献" not in p), "")
    if title_line:
        title_cn = re.sub(r"\s+", "", title_line)
        chinese_title_len = chinese_char_count(title_cn)
        if chinese_title_len:
            check("title_length_hint", chinese_title_len <= 25 or "—" not in title_cn, f"题名中文字符约 {chinese_title_len}；原则上不超 25 字且不设副标题，长题需导师确认", critical=False)

    return results


def render_markdown(results: Dict[str, object], source: Path) -> str:
    checks = results["checks"]
    metrics = results["metrics"]
    critical = results["critical"]
    warnings = results["warnings"]
    lines = [f"# 论文合规检查报告", "", f"文件：`{source}`", ""]
    lines.append("## 关键指标")
    for k, v in metrics.items():
        lines.append(f"- {k}: {v}")
    lines.append("")
    lines.append("## 检查结果")
    for item in checks:
        mark = "✅" if item["status"] == "pass" else "❌"
        lines.append(f"- {mark} **{item['name']}**：{item['detail']}")
    lines.append("")
    if critical:
        lines.append("## 必须修复")
        for x in critical:
            lines.append(f"- {x}")
        lines.append("")
    if warnings:
        lines.append("## 建议修复")
        for x in warnings:
            lines.append(f"- {x}")
        lines.append("")
    if not critical:
        lines.append("结论：未发现结构性硬伤；仍需人工核对真实数据、签名页、导师最新版模板和最终目录页码。")
    else:
        lines.append("结论：存在需修复的关键问题，不建议作为定稿提交。")
    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("input", type=Path)
    parser.add_argument("--report", type=Path, help="write markdown report")
    parser.add_argument("--json", type=Path, help="write raw json report")
    args = parser.parse_args()

    text, paras = extract_text(args.input)
    results = audit(text, paras)
    md = render_markdown(results, args.input)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(md, encoding="utf-8")
    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    print(md)
    return 1 if results["critical"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
