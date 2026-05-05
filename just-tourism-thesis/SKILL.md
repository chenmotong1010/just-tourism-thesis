---
name: just-tourism-thesis
description: create, revise, format, and audit jiangsu university of science and technology undergraduate tourism management theses and related graduation documents. use when the user asks to write a 江苏科技大学旅游管理专业本科毕业论文, thesis outline, opening report, task book, translation attachment, abstract, references, docx manuscript, or compliance check against the school format and senior thesis examples.
---

# 江苏科技大学旅游管理本科毕业论文

## Use this workflow every time

1. **Intake**: collect or infer `学生姓名、学号、学院、专业、指导教师、职称、中文题目、英文题目、日期、研究对象、数据来源、研究方法、是否需要 DOCX/表格/译文`。默认学院为“人文社科学院”，专业为“旅游管理”。缺失信息用醒目的占位符，不编造学生个人信息。
2. **Choose a thesis archetype** from [tourism-thesis-playbook.md](references/tourism-thesis-playbook.md): questionnaire/SPSS, online text analysis, GIS/spatial analysis, or qualitative case study.
3. **Draft from evidence**: use the user's data, uploaded materials, or current web/academic sources. Do not invent survey results, interview quotes, crawler data, statistical outputs, GIS outputs, policy facts, or references. If data is missing, write a compliant framework and mark empirical-result sections as `待用户提供数据后填充`.
4. **Apply JUST format** using [format-spec.md](references/format-spec.md). For DOCX output, use the bundled script `scripts/build_thesis_docx.py` or the docx skill, then render and visually inspect the pages before delivery.
5. **Audit before delivery** with `scripts/check_thesis_compliance.py` and the checklist in [quality-rubric.md](references/quality-rubric.md). Fix critical issues: structure, 摘要至参考文献有效字数, abstract length, references, citation order, heading levels, captions, page/header rules, and black—not blue—heading text.
6. **Deliver** the thesis or related document plus a short compliance report. For final thesis deliverables, prefer `.docx`; include a PDF only if requested.

## Non-negotiable academic rules

- The thesis is a Chinese-language tourism management undergraduate thesis unless the user explicitly asks for another language. 旅游管理专业按更严格口径执行：从**中文摘要开始，至参考文献结束**（含摘要、Abstract、目录、正文各章、结论/展望、参考文献；不含封面、内封、任务书、声明授权书、致谢、附录和归档表格）的有效字数目标为 **12000 字以上**。
- A complete thesis normally contains: 封面、内封、毕业设计（论文）任务书、原创性声明、版权使用授权书、中文摘要、英文摘要、目录、正文、参考文献、致谢、附录（按需）。
- 中文题目原则上不超过 25 字且不设副标题. If the examples use a dash-style case subtitle, warn the user that it may need advisor approval.
- 摘要不少于 300 汉字. It must state research object, method, major findings, contribution/meaning, and practical implications. Do not include citations, formulas, or tables in abstracts.
- Keywords: default to 3-5 Chinese keywords and matching lowercase English keywords; allow 6 only when useful.
- References: thesis-type work needs at least 20 formal references, foreign references, at least one third from the most recent five years, and recent references from the most recent two years when possible. Web pages do not count toward the minimum unless the school/advisor allows them.
- In-text citations use sequential square-bracket numbers, normally superscript, e.g. `文旅融合研究不断深化[1]`; if referring to the source grammatically, use `由文献[8，10～14]可知`.
- Never place citation marks in headings. Do not cite sources that were not read or used. Do not list references absent from the text.
- Figures and tables must be introduced in the preceding text, numbered by chapter (`图 3.1`, `表 4.2`), and captioned. Table titles go above tables; figure titles go below figures.

## Output quality style

- Write in restrained academic Chinese: objective, evidence-based, precise, no marketing tone, no empty slogans.
- Use the pattern “背景/问题 - 方法/数据 - 结果/发现 - 讨论/建议 - 局限/展望”.
- Build tourism management papers around a visible theoretical lens, such as 推拉理论、旅游体验理论、消费者行为理论、文化认同理论、目的地形象理论、感知价值理论、文化生态学理论、空间分析理论.
- Tie every empirical chapter to a method and dataset. For questionnaire papers, report reliability/validity and correlation/regression or structural analysis only when actual data or output is supplied. For online-text papers, report collection platform, period, cleaning rules, coding framework, high-frequency words, semantic network or sentiment/theme analysis only when text data or computed outputs are supplied.

## Bundled resources

- Format and compliance rules: [format-spec.md](references/format-spec.md)
- Thesis writing archetypes and chapter templates: [tourism-thesis-playbook.md](references/tourism-thesis-playbook.md)
- Graduation forms and translation attachment guidance: [forms-and-translation.md](references/forms-and-translation.md)
- Quality rubric and pre-submit checklist: [quality-rubric.md](references/quality-rubric.md)
- Thesis JSON schema and sample input: [thesis-json-schema.md](references/thesis-json-schema.md), [assets/thesis_input_template.json](assets/thesis_input_template.json)

## Scripts

Use scripts from the skill directory with the container tool.

```bash
python scripts/build_thesis_docx.py assets/thesis_input_template.json /mnt/data/thesis.docx
python scripts/check_thesis_compliance.py /mnt/data/thesis.docx --report /mnt/data/compliance_report.md
python scripts/make_project_docs.py assets/thesis_input_template.json /mnt/data/project_docs.docx
python scripts/build_translation_docx.py assets/translation_input_template.json /mnt/data/translation.docx
```

After creating or editing DOCX files, render and visually inspect them before delivery. Confirm heading text is black, not Word-default blue.
