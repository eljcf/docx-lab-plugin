<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="88" height="88" />

# docx-lab-plugin

**In-place OOXML template filling, WPS Office compatibility sanitization, and Word-free PDF export for structured `.docx` reports.**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563.svg)](#quick-start)
[![License: MIT](https://img.shields.io/badge/license-MIT-10B981.svg)](./LICENSE)

**English** | [简体中文](./README_zh-CN.md)

[What It Solves](#what-problem-we-solve) &#183;
[Visual Showcase](#visual-showcase) &#183;
[How It Works](#how-it-works) &#183;
[Quick Start](#quick-start) &#183;
[MCP & Plugin](#mcp-server--ai-agent-plugin) &#183;
[Evaluation](#evaluation--benchmarks) &#183;
[Contributing](#contributing)

</div>

---

## Visual Showcase

Generated directly from the bundled [`examples/lab_report/`](./examples/lab_report/) fixture — **zero Microsoft Word, zero WPS Office, zero manual formatting** (click any page to open the full [`output_example.pdf`](./examples/lab_report/output_example.pdf)):

<table>
  <thead>
    <tr>
      <th align="center" width="50%">Before — Raw Template (<code>template.docx</code>)</th>
      <th align="center" width="50%">After — In-Place Fill &amp; WPS Sanitize (<code>output_example.pdf</code>)</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td align="center">
        <a href="./examples/lab_report/template.docx">
          <img src="./docs/assets/before_template_page1.png" alt="Raw template page 1 showing blank multi-slot cover underlines and body table leaking onto cover page" width="380" />
        </a>
      </td>
      <td align="center">
        <a href="./examples/lab_report/output_example.pdf">
          <img src="./docs/assets/showcase/page_01.png" alt="Sanitized page 1 showing isolated cover page with filled fields and intact multi-slot underlines" width="380" />
        </a>
      </td>
    </tr>
    <tr>
      <td><sub>Blank fragmented cover slots · missing hard break pulls body table onto Page 1 · <code>7/12</code> audit</sub></td>
      <td><sub>Isolated cover page · all 3 independent underlines intact on <code>报告人/学号/班级</code> · <code>12/12</code> audit PASS</sub></td>
    </tr>
  </tbody>
</table>

| [![Page 1: Cover](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![Page 2: Body & Code](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![Page 3: Figures](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![Page 4: Sign-Off](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| **Page 1** · Isolated Cover | **Page 2** · Cloned Body & Code | **Page 3** · Fitted Screenshots | **Page 4** · Intact Sign-Off |

<details>
<summary>Reproduce this exact 4-page PDF from the bundled example</summary>

```bash
uv run --extra preview docx-lab fill \
  examples/lab_report/template.docx \
  examples/lab_report/payload.json \
  -o /tmp/example_filled.docx \
  --audit \
  --pdf /tmp/example_filled.pdf
```

</details>

---

## What Problem We Solve

Automating university lab reports, QA test reports, and institutional Word forms runs into four recurring engineering challenges:

1. **Preserving untagged institutional templates**: Real-world `.docx` templates carry headers/footers, different-first-page rules, outer-thick/inner-thin table borders, custom cell margins, fragmented cover runs, multi-slot underline lines (`报告人：___ 学号：___ 班级：___`), and fixed teacher sign-off blocks — without pre-authored template tags.
2. **Preventing WPS Office rendering drift**: Documents that open cleanly in Microsoft Word often break in WPS Office due to missing trailing-space underlines, floating image shifts, unsynced `tblGrid`/`tcW` column widths, `hRule="exact"` row clipping, East Asian font fallbacks, or duplicate drawing node IDs.
3. **Exporting high-fidelity PDFs without Word or WPS installed**: Many Windows, macOS, Linux, and CI environments do not have desktop office suites installed, blocking automated PDF delivery and page-level visual inspection.
4. **Giving AI agents a deterministic document interface**: Coding agents excel at running experiments, capturing screenshots, and emitting structured JSON — not hand-authoring fragile OOXML trees.

---

## How It Works

```mermaid
flowchart LR
    T["Source Template (.docx)"] --> I["1. Inspector\nCover slots · red hints · WPS diagnostics"]
    I --> P["2. Structured JSON Payload\ncover_fields · sections · keep_together"]
    P --> F["3. In-Place OOXML Patcher\nStyle-DNA clone · run-level underlines · inline figures"]
    F --> S["4. 7-Point WPS Sanitizer\nulTrailSpace · hard break · fixed grid · unique IDs"]
    S --> A["5. 12-Point OOXML Auditor\nHardened ZIP/XML check (12/12 PASS)"]
    A --> C["6. Word-Free PDF Exporter\nRust+Skia dxpdf · LibreOffice fallback · PNG previews"]
```

### Design Principles

- **In-Place OOXML Surgery**: Mutates only target cover runs and fillable table cells while leaving untouched XML parts (headers, footers, page numbers, borders, cell margins, signature rows) byte-faithful.
- **Style-DNA Cloning**: Automatically extracts `<w:pPr>` and `<w:rPr>` from existing body paragraphs inside the template so newly inserted paragraphs match native typography, indentation, and line spacing.
- **Built-In WPS Hygiene & Deterministic Auditing**: Applies 7 targeted OOXML compatibility passes before saving and verifies 12 structural invariants via `audit_docx()` (with `--strict` exit-code gating for CI).
- **Zero-Suite Cross-Platform PDF Rendering**: Uses prebuilt [`dxpdf`](https://github.com/nerdy-pro/dxpdf) wheels (Rust + Skia) by default across Windows, macOS, and Linux, with automatic fallback to local LibreOffice (`soffice`) when `engine="auto"`.

<details>
<summary>View all 7 WPS sanitization passes &amp; 12 automated OOXML audit checks</summary>

| # | Sanitization Pass / Audit Check | What It Guarantees |
| :-: | :--- | :--- |
| 1 | `w:compat/w:ulTrailSpace` (`wps_ul_trail_space`) | Keeps trailing spaces underlined on cover lines in WPS Office |
| 2 | Hard cover page break (`cover_page_break`) | Injects `<w:br w:type="page"/>` cleanly before the first table so Page 1 never pulls body rows up |
| 3 | Fixed table layout (`table_fixed_layout`) | Writes `<w:tblLayout w:type="fixed"/>` in strict `CT_TblPr` schema order and syncs `tblGrid`/`tcW` safely with `gridSpan`/`vMerge` |
| 4 | Row height & split hygiene (`exact_row_height`) | Relaxes `hRule="exact"` to `"atLeast"` on long/content cells to prevent clipping; adds `w:cantSplit` to compact tail blocks (`指导教师批阅意见`, `备注`) |
| 5 | Inline container-fitted images (`inline_images_only`, `image_width_fit`) | Enforces `wp:inline` (`anchor=0`), computes exact inner cell width (`tcW - leftMar - rightMar`) via native PNG/JPEG header parsing, caps portrait height (`<= 11.5 cm`), and glues captions with `keep_with_next` |
| 6 | Globally unique drawing IDs (`unique_drawing_ids`) | Re-indexes all `wp:docPr` and `pic:cNvPr` nodes to prevent repair warnings in Word/WPS |
| 7 | Explicit East Asian fonts & integrity (`east_asia_font_coverage`, `no_residual_red_hints`, `xml_and_media_integrity`, `header_footer_integrity`, `table_borders`) | Writes `w:eastAsia`/`w:ascii`/`w:hAnsi` on edited runs, clears red instructional prompts, verifies zero dangling media `rId`s with XXE-hardened XML parsing, and confirms zero phantom header/footer XML parts |

</details>

---

## Quick Start

Requires **Python 3.10+** and [`uv`](https://docs.astral.sh/uv/). Works identically on **Windows, macOS, and Linux** — no Microsoft Word, WPS Office, or Rust toolchain needed.

### 1. Install

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin

# Core CLI, SDK, MCP server, and Rust dxpdf PDF engine
uv sync

# Optional: add PyMuPDF for PNG page previews & evaluation script
uv sync --extra preview
```

### 2. Run on the Bundled Example (`examples/lab_report/`)

```bash
# Step 1: Inspect fillable cover fields, table sections, and WPS risks
uv run docx-lab inspect examples/lab_report/template.docx --out slots.json

# Step 2: Fill in-place, sanitize for WPS, run 12-point audit, and export PDF
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx \
  --audit \
  --pdf report_filled.pdf

# Step 3: Gate in CI or render 150 DPI PNG previews for visual verification
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

> [!TIP]
> **Windows PowerShell**: Replace `\` line continuations with `` ` `` (backtick) or run each command on a single line. Relative image paths in `payload.json` support both `/` and `\` separators, and CLI stdio automatically configures UTF-8 safely on Windows consoles.

<details>
<summary>Expected JSON output from Step 2 (abbreviated)</summary>

```json
{
  "output_path": "report_filled.docx",
  "filled_cover_fields": ["专业", "报告人", "学号", "班级", "实验时间", "实验报告提交时间"],
  "filled_sections": ["实验步骤与结果", "实验结论"],
  "images_inserted": 2,
  "sanitized": true,
  "audit": { "passed": true, "pass_count": 12, "total_checks": 12, "issues": [] },
  "pdf": { "pdf_path": "report_filled.pdf", "engine": "dxpdf", "size_bytes": 406582, "elapsed_ms": 286.2 }
}
```

</details>

### 3. Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
summary = fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
audit = audit_docx("report_filled.docx")
assert audit["passed"], audit["issues"]

pdf_info = convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
png_pages = render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

---

## MCP Server & AI Agent Plugin

This repository ships simultaneously as a **FastMCP stdio server** (`docx-lab-mcp`, compatible with `mcp` v1 and v2) and a ready-to-load **Antigravity Plugin Bundle** (`plugin.json`, `mcp_config.json`, `skills/lab-report-docx/SKILL.md`, `assets/logo.svg`).

| MCP Tool | Purpose |
| :--- | :--- |
| `inspect_docx_template` | Discover cover slots, fillable table sections, red prompts, usable cell widths, and WPS diagnostics |
| `fill_docx_report` | Patch template in-place from JSON payload, run WPS sanitization + 12-point audit, and optionally export PDF |
| `audit_docx_wps` | Run the 12-point OOXML & WPS compatibility audit on any `.docx` file |
| `convert_docx_to_pdf` | Export PDF (`auto` / `dxpdf` / `libreoffice`) and optionally render PNG pages for agent visual checks |

- **Antigravity Plugin**: Clone or symlink this repo into `~/.gemini/config/plugins/docx-lab-plugin` (or `.agents/plugins/docx-lab-plugin`).
- **Claude Code**:
  ```bash
  claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp
  ```
- **Verify locally with MCP Inspector**:
  ```bash
  npx @modelcontextprotocol/inspector uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp
  ```

<details>
<summary>Cursor / Claude Desktop JSON configuration (macOS, Linux &amp; Windows)</summary>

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

On Windows, pass a forward-slash or escaped path such as `"C:/Users/YourName/docx-lab-plugin"`.

</details>

---

## Evaluation & Benchmarks

Every metric below is generated by the reproducible evaluation suite ([`eval/run_eval.py`](./eval/run_eval.py)) and committed to [`eval/results/latest.json`](./eval/results/latest.json). See [`BENCHMARKS.md`](./BENCHMARKS.md) for environment details, caveats, and metric formulas.

| Scenario | Audit Before | Audit After | PDF Valid / Pages | Median `dxpdf` Latency (Darwin arm64) | Result |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report` (bundled example) | `7/12` | **`12/12`** | Yes / 4 pages | `191.4 ms` | PASS |
| `complex_merged_stress` (`gridSpan`/`vMerge`, OMML math, `tblHeader`) | `7/12` | **`12/12`** | Yes / 3 pages | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait` (no ref body, tall JPEG cap, untouched `exact` row) | — | **`12/12`** | Yes / 2 pages | `97.9 ms` | PASS |
| `negative_robustness` (corrupt ZIP, strict raw audit, missing image) | — | **3/3 checks** | — | — | PASS |

Reproduce all evaluations and the cross-platform `pytest` suite locally:

```bash
uv run --extra dev pytest -v
uv run --extra dev python eval/run_eval.py --check
```

---

## Scope, Limitations & Security

- **In Scope**: `.docx` (OOXML) lab reports, technical reports, and structured tabular forms with cover underlines, text, code blocks, PNG/JPEG figures, merged tables, basic OMML math formulas, and headers/footers.
- **Known Limitations**:
  - Legacy binary `.doc` files must be converted to `.docx` first (e.g., via LibreOffice headless).
  - Advanced Word-specific visual objects (WordArt, SmartArt, complex floating text-wrap shapes) may render differently across lightweight engines; pass `--engine libreoffice` when LibreOffice is installed for full-suite fallback.
  - PDF glyph metrics depend on installed system CJK fonts (macOS/Windows ship standard CJK fonts; minimal Linux servers may need Noto/Source Han fonts).

> [!IMPORTANT]
> **Local-First & Security**: All document processing runs locally with zero outbound telemetry, XXE-hardened XML parsing (`resolve_entities=False, no_network=True`), and `shell=False` subprocess execution. See [`SECURITY.md`](./SECURITY.md) for full details and vulnerability reporting.

---

## Contributing

Contributions are welcome — especially anonymized edge-case `.docx` templates and WPS compatibility findings. Please read [`CONTRIBUTING.md`](./CONTRIBUTING.md) before opening a pull request.

## Acknowledgements

`docx-lab-plugin` builds directly on outstanding open-source foundations:
- [`python-docx`](https://github.com/python-openxml/python-docx) & [`lxml`](https://lxml.de/) — OOXML package and XML manipulation
- [`dxpdf`](https://github.com/nerdy-pro/dxpdf) — lightweight MIT-licensed Rust + Skia DOCX-to-PDF engine
- [`PyMuPDF`](https://github.com/pymupdf/PyMuPDF) — fast PDF page rendering for visual verification
- [`Model Context Protocol Python SDK`](https://github.com/modelcontextprotocol/python-sdk) — standard AI agent tool transport
- [`LibreOffice`](https://www.libreoffice.org/) — optional full-suite headless PDF fallback
- [`uv`](https://github.com/astral-sh/uv) — fast, reproducible cross-platform Python packaging

## License

Released under the [MIT License](./LICENSE). See [`CHANGELOG.md`](./CHANGELOG.md) for release history.
