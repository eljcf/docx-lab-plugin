<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="72" height="72" />

# docx-lab-plugin

**Edit `.docx` files in place · Create new `.docx` from JSON · Open cleanly in Word and WPS**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#install-as-an-agent-plugin)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

[简体中文](./README.md) | **English**

[What it does](#what-it-does) · [Install](#install-as-an-agent-plugin) · [Quick start](#quick-start) · [Operations & blocks](#operations--blocks) · [Compatibility & limits](#compatibility--limits)

</div>

<p align="center">
  <img src="./docs/assets/architecture_en.svg" alt="docx-lab-plugin architecture: Read Structure -> Edit In Place or Create From JSON -> Clean Word and WPS .docx" width="100%" />
</p>

---

## What it does

Focused strictly on reading, editing, and creating `.docx` files—no validation pipelines, no template banks, and no heavy PDF/screenshot dependencies:

| Job | MCP Tool | CLI Command | Python SDK | Summary |
| :--- | :--- | :--- | :--- | :--- |
| **Read structure** | `inspect_docx_structure` | `docx-lab inspect` | `inspect_docx()` | Page setup, default fonts, indexed outline of headings/paragraphs/tables, and template form slots |
| **Modify existing** | `edit_docx_file` | `docx-lab edit` | `edit_docx()` | Modify content while preserving styles, headers/footers, and borders; inserted text clones nearby formatting |
| **Create new** | `create_docx_file` | `docx-lab create` | `create_docx()` | Build a clean `.docx` directly from JSON blocks (headings, lists, tables, images, code, page numbers) |

---

## Install as an agent plugin

> Requires **Python 3.10+** and [`uv`](https://docs.astral.sh/uv/). Works across Windows, macOS, and Linux without needing Word or WPS installed at runtime.

### One-prompt AI Agent install

```text
Install https://github.com/eljcf/docx-lab-plugin and configure the plugin or MCP server for your current platform.
```

### One-prompt version check & update

Already installed an earlier version? Paste this prompt into your AI Agent to check and update:

```text
Check my locally installed docx-lab-plugin version (via docx-lab -V or plugin.json), compare it against the latest version on https://github.com/eljcf/docx-lab-plugin, and update it for my current platform if outdated.
```

### Manual install

| Platform | Command |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin` |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin` → `claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` → `codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin` |

<details>
<summary>Standalone MCP server or skill-only setup</summary>

- **Claude Code MCP**: `claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex MCP**: `codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Skill only**: Copy [`skills/docx-lab`](./skills/docx-lab/SKILL.md) into `~/.agents/skills/`
- **Generic `mcp.json`**:

```json
{
  "mcpServers": {
    "docx-lab-plugin": {
      "command": "uv",
      "args": ["run", "--directory", "/ABSOLUTE/PATH/TO/docx-lab-plugin", "docx-lab-mcp"]
    }
  }
}
```

</details>

---

## Quick start

### CLI

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin
uv sync

# 1. Inspect outline indices and fillable template slots
uv run docx-lab inspect examples/lab_report/template.docx

# 2. Edit / fill an existing .docx in place
uv run docx-lab edit examples/lab_report/template.docx examples/lab_report/fill_ops.json -o report.docx

# 3. Create a new .docx from a JSON spec
uv run docx-lab create examples/create/spec.json -o summary.docx
```

### Python SDK

```python
from docx_lab_plugin import create_docx, edit_docx, inspect_docx

# Modify an existing .docx while keeping its original layout
info = inspect_docx("contract.docx")
edit_docx(
    "contract.docx",
    [
        {"op": "replace_text", "find": "2025", "replace": "2026"},
        {
            "op": "insert",
            "section_end": {"heading": "Section 3"},
            "blocks": [{"type": "paragraph", "text": "Addendum: **monthly reconciliation** applies."}],
        },
        {"op": "set_cell", "table": 0, "row": 1, "col": 2, "text": "Confirmed"},
    ],
    "contract_edited.docx",
)

# Create a new .docx directly from JSON
create_docx(
    {
        "header": "Weekly Report",
        "page_numbers": "Page {PAGE} of {NUMPAGES}",
        "blocks": [
            {"type": "title", "text": "Engineering Weekly Report"},
            {"type": "heading", "text": "1. Highlights", "level": 1},
            {"type": "bullet_list", "items": ["Refactored core editor", "Passed compatibility suite"]},
            {"type": "table", "rows": [["Module", "Status"], ["Editor", "Done"], ["Builder", "Done"]]},
        ],
    },
    "weekly_report.docx",
)
```

---

## Operations & blocks

Full schemas and locator syntax are documented in [`skills/docx-lab/SKILL.md`](./skills/docx-lab/SKILL.md).

- **8 atomic `edit` operations** (all-or-nothing; failures never write partial files):
  - `replace_text`: literal or regex replacement across split runs while keeping formatting (`scope`: `all` | `body` | `headers_footers`)
  - `insert`: insert blocks `after` / `before` a locator, at `section_end` of a heading, or `at` document `"start"` / `"end"`
  - `replace_paragraph`: rewrite a paragraph's text in place or replace it with blocks
  - `delete`: delete a single paragraph/table or a `target`..`through` range (preserving section breaks)
  - `set_cell` / `add_table_row` / `delete_table_row`: write or append cell content, clone row formatting to add rows, or remove rows
  - `fill_form`: fill template cover underline slots (with multi-slot width rebalancing) and table sections (clearing red hints and isolating cover sections)
- **10 shared content block types** (`edit` & `create`):
  - `title` · `heading` (levels 1–6) · `subheading` · `paragraph` (`**bold**` inline markup or rich `runs`)
  - `bullet_list` · `numbered_list` (multi-level nesting backed by schema-ordered `numbering.xml`)
  - `table` (shaded header row, `col_widths_cm`, alignment, `merge`)
  - `image` (auto-fitted to container width and page height, glued captions) · `code` (bordered shaded block) · `page_break`

---

## Compatibility & limits

- **Zero-warning Word & WPS output**:
  - **Touched-only normalization**: Untouched runs, inherited fonts, percentage tables, and shape/chart names are never overwritten.
  - **Strict ECMA-376 child ordering**: Every `w:pPr`, `w:rPr`, `w:tblPr`, `w:tcPr`, `w:trPr`, `w:sectPr`, and `w:compat` element is written in schema order; newly created documents set `compatibilityMode=15` (Word 2013+).
  - **Cross-suite layout fidelity**: Edited tables sync `tblGrid` widths and relax `exact` row-height clipping traps; cover blanks enable `w:ulTrailSpace`; duplicate `wp:docPr` IDs are deduplicated; illegal XML control characters are stripped.
- **Limits**:
  - `.docx` only. Legacy binary `.doc` / `.wps`, `.docm`, and Strict Open XML files must be re-saved as standard `.docx` first (clear errors are raised).
  - Supported images: `PNG`, `JPEG`, `GIF`, `BMP`, `TIFF` (convert `WebP` / `SVG` beforehand).
  - Source files are never overwritten unless `overwrite=True` / `--overwrite` is passed; saves are atomic.

---

## Development

```bash
uv sync --extra dev
uv run --extra dev pytest -q
```

[`SECURITY.md`](./SECURITY.md) · [`CONTRIBUTING.md`](./CONTRIBUTING.md) · [`CHANGELOG.md`](./CHANGELOG.md) · [MIT License](./LICENSE)
