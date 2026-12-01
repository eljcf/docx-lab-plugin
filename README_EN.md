<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="72" height="72" />

# docx-lab-plugin

**In-place `.docx` lab report filling · WPS Office sanitization · Word-free PDF export**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#quick-start)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

[简体中文](./README.md) | **English**

[Quick Start](#quick-start) · [Capabilities](#key-capabilities) · [How It Works](#how-it-works) · [Benchmarks](#benchmarks)

</div>

<p align="center">
  <a href="./examples/lab_report/output_example.pdf">
    <img src="./docs/assets/showcase_banner_en.png" alt="Before and after comparison of raw template vs in-place filled PDF output" width="100%" />
  </a>
</p>

<p align="center">
  <sub>Generated from <a href="./examples/lab_report/"><code>examples/lab_report/</code></a> · zero Microsoft Word or WPS Office required · click to view the <a href="./examples/lab_report/output_example.pdf">4-page PDF</a></sub>
</p>

<details>
<summary>View all 4 rendered pages (including Page 4 teacher sign-off block)</summary>

| [![Page 1: Cover](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![Page 2: Body & Code](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![Page 3: Figures](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![Page 4: Sign-Off](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| Page 1 · Isolated Cover | Page 2 · Cloned Body & Code | Page 3 · Fitted Screenshots | Page 4 · Sign-Off & Remarks |

</details>

---

## Quick Start

### Install via AI Agent (Recommended)

Send this single prompt to any AI Agent (Antigravity / DSH / Claude Code / Codex / Cursor):

```text
Install https://github.com/eljcf/docx-lab-plugin for my current agent platform, verify it works, and if `gh` CLI is signed in locally, feel free to star the repo.
```

> Requires **Python 3.10+** and [`uv`](https://docs.astral.sh/uv/) on Windows, macOS, or Linux — no Word or WPS needed.

### Manual Install

| Platform | Install |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | Desktop UI (**Plugins → Add Plugin**): paste `https://github.com/eljcf/docx-lab-plugin` (no CLI prefix); CLI: `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin` |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin` → `claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` → `codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin` |

<details>
<summary>Expand for CLI example · Python SDK · Standalone MCP &amp; Skill setup</summary>

#### Run the Bundled Example (`examples/lab_report/`)

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin
uv sync --extra preview

uv run docx-lab inspect examples/lab_report/template.docx --out slots.json
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

#### Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
assert audit_docx("report_filled.docx")["passed"]
convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

#### MCP Tools (`docx-lab-mcp`) & Standalone Setup

Exposes 4 stdio MCP tools: `inspect_docx_template`, `fill_docx_report`, `audit_docx_wps`, and `convert_docx_to_pdf`.

- **Claude Code**: `claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex**: `codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Skill only**: copy [`skills/lab-report-docx`](./skills/lab-report-docx/SKILL.md) into `~/.dsh/skills/` or `~/.agents/skills/`
- **Cursor / Claude Desktop** (`~/.cursor/mcp.json`):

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

## Key Capabilities

- **In-place OOXML editing**: Patches only target slots while keeping headers/footers, thick/thin borders, multi-slot cover underlines, and native typography intact.
- **WPS sanitization & auditing**: Automatically fixes trailing-space underlines, column drift, `hRule="exact"` clipping, and duplicate drawing IDs, gated by 12 automated checks.
- **Word-free PDF export**: Powered by prebuilt Rust + Skia (`dxpdf`) wheels across Windows, macOS, and Linux, with optional LibreOffice fallback.
- **Native multi-agent support**: Ships CLI, Python SDK, FastMCP server, and native plugin manifests for 5 major AI agent hosts with PNG visual review.

---

## How It Works

<p align="center">
  <img src="./docs/assets/architecture_en.svg" alt="docx-lab-plugin pipeline: Source Template -> Inspect Slots -> Fill & WPS Sanitize -> Audit & Export PDF" width="100%" />
</p>

<p align="center">
  <sub>Inspect slots &amp; risks → Clone native styles &amp; fill in-place → 7-point WPS sanitization → 12-point audit &amp; Word-free PDF / PNG output</sub>
</p>

<details>
<summary>View all 7 WPS sanitization passes &amp; 12 automated audit checks</summary>

| # | Check / Pass | What It Guarantees |
| :-: | :--- | :--- |
| 1 | `wps_ul_trail_space` | Injects `w:compat/w:ulTrailSpace` so trailing spaces keep underlines in WPS Office |
| 2 | `cover_page_break` | Inserts `<w:br w:type="page"/>` cleanly before the first table so Page 1 stays isolated |
| 3 | `table_fixed_layout` | Writes `w:tblLayout="fixed"` in strict `CT_TblPr` order and syncs column widths safely with `gridSpan`/`vMerge` |
| 4 | `exact_row_height` | Relaxes `hRule="exact"` to `"atLeast"` on dynamic & untouched long rows; adds `w:cantSplit` to compact tail blocks |
| 5 | `inline_images_only` & `image_width_fit` | Enforces `wp:inline`, scales PNG/JPEG to usable cell width (capping portrait height at `11.5 cm`), and glues captions with `keep_with_next` |
| 6 | `unique_drawing_ids` | Re-indexes all `wp:docPr` and `pic:cNvPr` IDs to prevent repair prompts in Word/WPS |
| 7 | `east_asia_font_coverage` / `no_residual_red_hints` / `xml_and_media_integrity` / `header_footer_integrity` / `table_borders` | Writes explicit CJK fonts, clears red hints, validates XML/media with XXE hardening, and creates zero phantom header/footer parts |

</details>

---

## Benchmarks

Generated by [`eval/run_eval.py`](./eval/run_eval.py) and archived in [`eval/results/latest.json`](./eval/results/latest.json). Full details in [`BENCHMARKS.md`](./BENCHMARKS.md).

| Scenario | Before | After | PDF Output | Median `dxpdf` Latency (Darwin arm64) | Result |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report` (bundled example) | `7/12` | **`12/12`** | Valid / 4 pages | `191.4 ms` | PASS |
| `complex_merged_stress` (`gridSpan`/`vMerge`, OMML math, `tblHeader`) | `7/12` | **`12/12`** | Valid / 3 pages | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait` (no ref body, tall JPEG cap, `exact` row) | — | **`12/12`** | Valid / 2 pages | `97.9 ms` | PASS |
| `negative_robustness` (corrupt ZIP, strict raw audit, missing image) | — | **3/3 checks** | — | — | PASS |

```bash
uv run --extra dev pytest -v && uv run --extra dev python eval/run_eval.py --check
```

---

## Scope & Security

- **Supported**: `.docx` lab reports, engineering reports, and structured forms (multi-slot cover underlines, code blocks, PNG/JPEG figures, merged tables, basic OMML math, headers/footers).
- **Limitations**: Legacy `.doc` files require conversion to `.docx` first; WordArt/SmartArt can use `--engine libreoffice`; minimal Linux images may need Noto/Source Han CJK fonts.
- **Local-First Security**: Zero telemetry, XXE-hardened XML parsing, and `shell=False` subprocess execution — see [`SECURITY.md`](./SECURITY.md).

---

## Contributing · Acknowledgements · License

- **Contributing**: Anonymized edge-case `.docx` templates, WPS fixes, and tests are welcome — see [`CONTRIBUTING.md`](./CONTRIBUTING.md).
- **Acknowledgements**: [`python-docx`](https://github.com/python-openxml/python-docx) · [`lxml`](https://lxml.de/) · [`dxpdf`](https://github.com/nerdy-pro/dxpdf) · [`PyMuPDF`](https://github.com/pymupdf/PyMuPDF) · [`MCP`](https://github.com/modelcontextprotocol/python-sdk) · [`LibreOffice`](https://www.libreoffice.org/) · [`uv`](https://github.com/astral-sh/uv).
- **License**: [MIT License](./LICENSE) · Release history in [`CHANGELOG.md`](./CHANGELOG.md).
