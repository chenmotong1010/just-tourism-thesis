# thesis json schema

The bundled scripts accept a practical JSON structure. Fields not supplied are filled with placeholders.

```json
{
  "metadata": {
    "college": "人文社科学院",
    "major": "旅游管理",
    "student_name": "张三",
    "student_id": "222211222000",
    "class_id": "222211222000",
    "advisor": "李老师",
    "advisor_title": "副教授",
    "date_cn": "二〇二六年六月",
    "date_numeric": "2026 年 6 月",
    "title_cn": "基于网络文本的××游客动机与体验研究",
    "title_en": "research on tourist motivation and experience of xx based on online textual data",
    "confidential": false
  },
  "abstract_cn": "不少于300汉字的中文摘要。",
  "keywords_cn": ["旅游体验", "网络文本", "推拉理论", "游客动机"],
  "abstract_en": "english abstract.",
  "keywords_en": ["tourism experience", "online texts", "push-pull theory", "tourist motivation"],
  "chapters": [
    {
      "title": "绪论",
      "sections": [
        {
          "title": "研究背景与意义",
          "subsections": [
            {"title": "研究背景", "paragraphs": ["正文段落。"]},
            {"title": "研究意义", "paragraphs": ["正文段落。"]}
          ]
        }
      ]
    }
  ],
  "references": [
    "[1] 作者.题名[J].刊名,2025,10(1):1-10."
  ],
  "acknowledgement": "致谢正文。",
  "appendices": [
    {"title": "调查问卷", "paragraphs": ["附录内容。"]}
  ],
  "task_book": {
    "research_direction": "旅游管理（旅游消费者行为方向）",
    "research_object": "××游客评论/问卷样本",
    "requirements": ["研究内容与要求条目。"],
    "deliverables": ["毕业论文（设计）", "专业文献翻译", "读书笔记及指导记录", "电子文档"],
    "schedule": ["第1-2周：查阅资料，完成开题报告。"],
    "main_references": ["[1] 作者.题名[J].刊名,2025,10(1):1-10."]
  }
}
```

## Tables and figures

`build_thesis_docx.py` supports optional block items in any subsection:

```json
{
  "title": "样本描述",
  "paragraphs": [
    "样本人口统计特征见表 4.1。",
    {"table_title": "样本人口统计特征", "headers": ["变量", "类别", "频数", "占比"], "rows": [["性别", "男", "120", "40.00%"]]},
    "由表 4.1 可知……"
  ]
}
```

For figure placeholders:

```json
{"figure_title": "技术路线", "note": "此处插入技术路线图"}
```

The script creates a captioned placeholder. Replace it with an actual image before final submission.
