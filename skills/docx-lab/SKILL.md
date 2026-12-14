---
name: docx-lab
description: >-
  Use this skill whenever the user wants to modify an existing Word `.docx`
  while keeping its layout (replace text, add/remove paragraphs, sections,
  tables, images, fill a form or lab-report template), or create a new `.docx`
  from their requirements. Output opens cleanly in Microsoft Word and WPS Office.
---

# DOCX: modify in place or create new

Two jobs, three tools. There is no audit, PDF or preview step: the tools write
schema-valid OOXML and apply the Word/WPS compatibility fixes automatically.

| Job | MCP tool | CLI |
|---|---|---|
| Read structure | `inspect_docx_structure(docx_path)` | `uv run docx-lab inspect file.docx` |
| Modify existing | `edit_docx_file(input_path, operations_json, output_path)` | `uv run docx-lab edit file.docx ops.json -o out.docx` |
| Create new | `create_docx_file(spec_json, output_path)` | `uv run docx-lab create spec.json -o out.docx` |

## A. Modify an existing `.docx`

1. `inspect_docx_structure` once to see the outline (`{"p": n}` paragraphs,
   `{"table": n}` tables with cell previews, `heading` levels) and, for
   templates, the `form` slots.
2. Call `edit_docx_file` once with all operations as a JSON array, applied in
   order and all-or-nothing:

```json
[
  {"op": "replace_text", "find": "2025年", "replace": "2026年"},
  {"op": "insert", "section_end": {"heading": "三、实施步骤"},
   "blocks": [{"type": "paragraph", "text": "新增一段，**重点**加粗。"}]},
  {"op": "insert", "after": "附件如下", "blocks": [{"type": "image", "path": "/abs/chart.png", "caption": "图1 数据趋势"}]},
  {"op": "replace_paragraph", "target": {"text": "联系人：", "match": "startswith"}, "text": "联系人：李四"},
  {"op": "set_cell", "table": 0, "row": 2, "col": 1, "text": "已完成"},
  {"op": "add_table_row", "table": 0, "values": ["4", "验收", "王五"]},
  {"op": "delete", "target": {"paragraph_index": 12}}
]
```

Choosing operations:
- Small wording changes → `replace_text` (formatting kept even when Word split the word across runs). Use `"scope": "headers_footers"` for 页眉/页脚.
- New content → `insert` with `after` / `before` / `section_end` (end of a heading's section) / `at: "start"|"end"`. New paragraphs automatically copy the formatting of nearby body text; pass `"like": LOC` to copy a specific paragraph instead.
- Rewrite one paragraph → `replace_paragraph` with `text` (keeps its formatting) or `blocks`.
- Tables → `set_cell` (`mode: "append"` to keep existing text), `add_table_row` (clones the row format), `delete_table_row`. `col` is the cell index in the row as shown by inspect.
- Templates with `标签：____` blanks or table cells headed `实验步骤：` → `fill_form` with `cover_fields` and `sections` (keys = labels/headings from `form`). Red hint text in filled cells is removed.

Locators (LOC): `"text contained"`, `{"text": "...", "match": "contains|exact|startswith|regex", "occurrence": 2}`, `{"heading": "..."}`, `{"paragraph_index": n}`, `{"table_index": n}`.

## B. Create a new `.docx`

Call `create_docx_file` with a spec. Only include what the user asked for; the
defaults already follow common Chinese document conventions (A4, 宋体/Times New Roman
小四, 1.5 line spacing, 2-character first-line indent, 黑体 headings).

```json
{
  "page": {"size": "A4", "orientation": "portrait"},
  "font": {"east_asia": "宋体", "latin": "Times New Roman", "size_pt": 12, "line_spacing": 1.5},
  "header": "XX公司", "page_numbers": "第 {PAGE} 页 共 {NUMPAGES} 页",
  "properties": {"title": "年度总结", "author": "张三"},
  "blocks": [
    {"type": "title", "text": "2026 年度工作总结"},
    {"type": "heading", "text": "一、工作概况", "level": 1},
    {"type": "paragraph", "text": "全年完成项目 **12** 个。"},
    {"type": "bullet_list", "items": ["项目 A", {"text": "项目 B", "items": ["子任务"]}]},
    {"type": "table", "rows": [["指标", "目标", "完成"], ["营收", "100", "120"]], "col_widths_cm": [4, 3, 3]},
    {"type": "page_break"},
    {"type": "paragraph", "text": "XX部门", "align": "right"}
  ]
}
```

## Block types (shared by insert / create / fill_form)

`title` · `heading` (`level` 1-6) · `paragraph` (`text` with `**bold**`, or `runs`:
`[{"text","bold","italic","underline","color":"FF0000","size_pt","font","highlight","superscript","subscript"}]`,
optional `align`, `style`) · `subheading` · `bullet_list` / `numbered_list` (`items`, nested via
`{"text","items"}`) · `table` (`rows`, `header`, `col_widths_cm`, `col_align`, `merge: [[r1,c1,r2,c2]]`) ·
`image` (`path`, `caption`, `width_cm` or `max_width_ratio`; PNG/JPEG/GIF/BMP/TIFF) · `code` · `page_break`.

## Rules

- Use absolute image paths. Legacy `.doc` / `.wps` must be saved as `.docx` first.
- Write to a new `output_path` (default `<name>_edited.docx`); only pass `overwrite=true` when the user asks to modify the original file.
- The tool result already reports what changed (`replacements`, `filled_*`, `unfilled_cover_fields`, `unmatched_sections`). Fix and rerun only if those show a miss; no separate verification pass is needed.
