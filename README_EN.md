<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="76" height="76" />

# docx-lab-plugin

**In-place OOXML template filling, WPS Office compatibility sanitization, and Word-free PDF export for structured `.docx` reports.**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#quick-start)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

[简体中文](./README.md) | **English**

[Quick Start](#quick-start) · [Manual Install](#option-2-manual-install-by-platform) · [What We Solve](#what-problem-we-solve) · [How It Works](#how-it-works) · [Benchmarks](#evaluation--benchmarks)

</div>

<p align="center">
  <a href="./examples/lab_report/output_example.pdf">
    <img src="./docs/assets/showcase_banner_en.png" alt="Before and after comparison of raw template vs in-place filled PDF output" width="100%" />
  </a>
</p>

<p align="center">
  <sub>Generated directly from <a href="./examples/lab_report/"><code>examples/lab_report/</code></a> · zero Microsoft Word or WPS Office required · click image to inspect the full <a href="./examples/lab_report/output_example.pdf">4-page PDF</a></sub>
</p>

<details>
<summary>View all 4 rendered pages (including Page 4 teacher sign-off block)</summary>

| [![Page 1: Cover](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![Page 2: Body & Code](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![Page 3: Figures](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![Page 4: Sign-Off](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| Page 1 · Isolated Cover | Page 2 · Cloned Body & Code | Page 3 · Fitted Screenshots | Page 4 · Sign-Off & Remarks |

</details>

---

## Quick Start

Requires **Python 3.10+** and [`uv`](https://docs.astral.sh/uv/). Works identically on **Windows, macOS, and Linux** — no Word, WPS, or Rust toolchain needed.

### Option 1: Send This Prompt to Your AI Agent (Recommended)

Copy and send the prompt below to any AI Agent (**Antigravity / DeepSeek Harness (`dsh`) / Claude Code / OpenAI Codex / Cursor**, etc.) — it will detect your platform, install `docx-lab-plugin`, and verify everything automatically:

```text
Please install the open-source plugin docx-lab-plugin (https://github.com/eljcf/docx-lab-plugin) for me:

1. Check that Python 3.10+ and uv are available (install uv if missing), then install using the method matching your current agent platform:
   - Antigravity: `agy plugin install https://github.com/eljcf/docx-lab-plugin`
   - DeepSeek Harness (dsh): in Desktop/Web UI, open Plugins -> Add Plugin and paste `https://github.com/eljcf/docx-lab-plugin` directly (do NOT paste a `dsh plugin ...` CLI prefix; if GitHub access is restricted, git clone locally and enter the absolute directory path); via CLI run `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin`
   - Claude Code: `claude plugin marketplace add eljcf/docx-lab-plugin` then `claude plugin install docx-lab-plugin@docx-lab-plugin`
   - OpenAI Codex: `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` then `codex plugin add docx-lab-plugin@docx-lab-plugin`
   - Cursor: `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin`
   - Other agents / CLI only: `git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin && uv sync`
2. Run a quick verification to confirm `docx-lab` or the MCP tools are ready.
3. Once verified, if `gh` CLI is signed in locally, feel free to star `eljcf/docx-lab-plugin` for me (skip if not installed or not signed in).
```

> Once installed, simply pass your template and notes to the agent, e.g.: `Fill ./template.docx in-place with docx-lab-plugin using the notes and screenshots in ./notes/, verify 12/12 WPS audit checks, and export a PDF with page-by-page visual review.`

### Option 2: Manual Install by Platform

| Platform | Install |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | **Desktop / Web UI**: open **Plugins → Add Plugin** and paste `https://github.com/eljcf/docx-lab-plugin` (paste only the repo URL, **not a CLI command**; if offline/behind a proxy, `git clone` first and enter the local absolute path)<br>**CLI**: `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin` (replace `web` with your active profile) |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin`<br>`claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git`<br>`codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | macOS / Linux: `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin`<br>PowerShell: `git clone https://github.com/eljcf/docx-lab-plugin.git "$HOME\.cursor\plugins\local\docx-lab-plugin"` |

<details>
<summary>Expand for CLI example · Python SDK · Standalone MCP &amp; Skill setup</summary>

#### Run the Bundled Example via CLI (`examples/lab_report/`)

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin
uv sync --extra preview

# Inspect slots -> fill in-place + sanitize for WPS + 12-point audit + export PDF
uv run docx-lab inspect examples/lab_report/template.docx --out slots.json
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf

# Strict CI audit gate & 150 DPI PNG page previews
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

> On Windows PowerShell, replace `\` line continuations with `` ` `` or run on a single line. Relative image paths in `payload.json` accept both `/` and `\`, and CLI stdio handles UTF-8 automatically.

#### Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
assert audit_docx("report_filled.docx")["passed"]
convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

#### Built-In MCP Tools (`docx-lab-mcp`) & Standalone Setup

| MCP Tool | Purpose |
| :--- | :--- |
| `inspect_docx_template` | Discover cover slots, fillable table sections, red prompts, usable cell widths, and WPS diagnostics |
| `fill_docx_report` | Patch template in-place from JSON, apply WPS sanitization + 12-point audit, and optionally export PDF |
| `audit_docx_wps` | Run the 12-point OOXML fidelity & WPS compatibility audit on any `.docx` |
| `convert_docx_to_pdf` | Export PDF (`auto` / `dxpdf` / `libreoffice`) with optional PNG page previews |

- **Claude Code standalone MCP**: `claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex standalone MCP**: `codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Skill-only install (no plugin)**: copy [`skills/lab-report-docx`](./skills/lab-report-docx/SKILL.md) into `~/.dsh/skills/` or `~/.agents/skills/`
- **Local MCP Inspector**: `npx @modelcontextprotocol/inspector uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Cursor / Claude Desktop standalone MCP JSON** (`~/.cursor/mcp.json`):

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

## What Problem We Solve

Institutional lab reports, QA test reports, and structured Word forms usually arrive as **untagged `.docx` files**. Automating them reliably runs into four recurring engineering challenges:

| Engineering Pain Point | How `docx-lab-plugin` Solves It |
| :--- | :--- |
| **Fragile, untagged institutional layouts**<br>Headers/footers, different-first-page rules, thick/thin borders, fragmented cover runs, and multi-slot underline lines (`报告人：__ 学号：__ 班级：__`) | **In-place OOXML surgery**: patches only target slots while keeping untouched XML parts intact; clones `<w:pPr>` / `<w:rPr>` style DNA from existing body paragraphs |
| **WPS Office cross-suite rendering drift**<br>Missing trailing-space underlines, column drift, `hRule="exact"` row clipping, CJK font fallback, and duplicate drawing ID warnings | **7-point WPS sanitizer + 12-point auditor**: automatically normalizes WPS hazards before saving and verifies invariants via `audit_docx()` (`--strict` CI gate) |
| **Word-free PDF export & visual verification**<br>Many Windows, macOS, Linux, and CI environments have neither Word nor WPS installed | **Built-in Rust + Skia (`dxpdf`) rendering**: zero-suite PDF export in milliseconds across all three OSes, with optional automatic LibreOffice fallback |
| **Giving AI agents a safe document interface**<br>Agents excel at running labs, capturing screenshots, and writing JSON — not hand-editing brittle OOXML | **CLI + Python SDK + FastMCP + 5-platform native plugins**: single-source [`SKILL.md`](./skills/lab-report-docx/SKILL.md) drives end-to-end PNG visual verification |

---

## How It Works

<p align="center">
  <img src="./docs/assets/architecture_en.svg" alt="docx-lab-plugin pipeline: Source Template -> Inspect Slots -> Fill & WPS Sanitize -> Audit & Export PDF" width="100%" />
</p>

1. **Template Inspection (`inspect_docx`)**: Discovers fragmented/multi-slot cover fields, red prompt cells, usable inner cell widths, and WPS layout risks.
2. **Style-DNA Cloning & Patching (`fill_docx_inplace`)**: Preserves independent cover underlines, clears red prompt hints, clones native body typography, renders WPS-native shaded code blocks, and fits inline PNG/JPEG figures proportionally to cell width (`tcW - leftMar - rightMar`) with glued captions.
3. **7-Point WPS Sanitization & 12-Point Audit (`sanitize_for_wps` / `audit_docx`)**: Injects `w:ulTrailSpace`, isolates cover with a hard page break, locks `w:tblLayout="fixed"` in strict `CT_TblPr` schema order, relaxes `hRule="exact"` on long cells, protects compact sign-off blocks (`w:cantSplit`), assigns globally unique drawing IDs, and verifies XXE-hardened XML/media integrity.
4. **Word-Free PDF & PNG Previews (`convert_to_pdf` / `render_pdf_pages`)**: Uses prebuilt Rust + Skia `dxpdf` wheels by default, falling back to local LibreOffice (`soffice`) automatically under `engine="auto"`.

<details>
<summary>View all 7 WPS sanitization passes &amp; 12 automated OOXML audit checks</summary>

| # | Audit Check / Sanitization Pass | What It Guarantees |
| :-: | :--- | :--- |
| 1 | `wps_ul_trail_space` | Injects `w:compat/w:ulTrailSpace` so trailing spaces keep underlines in WPS Office |
| 2 | `cover_page_break` | Inserts `<w:br w:type="page"/>` cleanly before the first table so Page 1 stays isolated |
| 3 | `table_fixed_layout` | Writes `w:tblLayout="fixed"` in strict `CT_TblPr` order and syncs `tblGrid`/`tcW` safely with `gridSpan`/`vMerge` |
| 4 | `exact_row_height` | Relaxes `hRule="exact"` to `"atLeast"` on dynamic & untouched long rows; adds `w:cantSplit` to compact tail blocks |
| 5 | `inline_images_only` & `image_width_fit` | Enforces `wp:inline` (`anchor=0`), parses PNG/JPEG headers natively, caps portrait height (`<= 11.5 cm`), and glues captions with `keep_with_next` |
| 6 | `unique_drawing_ids` | Re-indexes all `wp:docPr` and `pic:cNvPr` nodes to prevent repair dialogs in Word/WPS |
| 7 | `east_asia_font_coverage` / `no_residual_red_hints` / `xml_and_media_integrity` / `header_footer_integrity` / `table_borders` | Writes explicit `w:eastAsia`/`w:ascii`/`w:hAnsi`, clears red prompts, validates XML & media `rId`s with XXE protection, and creates zero phantom header/footer parts |

</details>

---

## Evaluation & Benchmarks

All metrics below are generated by [`eval/run_eval.py`](./eval/run_eval.py) and archived in [`eval/results/latest.json`](./eval/results/latest.json). See [`BENCHMARKS.md`](./BENCHMARKS.md) for environment caveats and metric definitions.

| Scenario | Before | After | PDF Output | Median `dxpdf` Latency (Darwin arm64) | Result |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report` (bundled example) | `7/12` | **`12/12`** | Valid / 4 pages | `191.4 ms` | PASS |
| `complex_merged_stress` (`gridSpan`/`vMerge`, OMML math, `tblHeader`) | `7/12` | **`12/12`** | Valid / 3 pages | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait` (no ref body, tall JPEG cap, untouched `exact` row) | — | **`12/12`** | Valid / 2 pages | `97.9 ms` | PASS |
| `negative_robustness` (corrupt ZIP, strict raw audit, missing image) | — | **3/3 checks** | — | — | PASS |

```bash
uv run --extra dev pytest -v
uv run --extra dev python eval/run_eval.py --check
```

---

## Scope, Limitations & Security

- **In Scope**: `.docx` (OOXML) lab reports, technical reports, and structured forms with cover underlines, text, code blocks, PNG/JPEG figures, merged tables, basic OMML math formulas, and headers/footers.
- **Known Limitations**: Legacy binary `.doc` files must be converted to `.docx` first; WordArt/SmartArt/complex floating wrap objects can use `--engine libreoffice` when LibreOffice is installed; minimal Linux environments may need Noto/Source Han CJK fonts.

> [!IMPORTANT]
> **Local-First & Security**: Runs 100% locally with zero telemetry, XXE-hardened XML parsing (`resolve_entities=False, no_network=True`), and `shell=False` subprocess execution. See [`SECURITY.md`](./SECURITY.md).

---

## Contributing · Acknowledgements · License

- **Contributing**: Anonymized edge-case `.docx` templates, WPS fixes, and tests are welcome — see [`CONTRIBUTING.md`](./CONTRIBUTING.md).
- **Acknowledgements**: Built on [`python-docx`](https://github.com/python-openxml/python-docx), [`lxml`](https://lxml.de/), [`dxpdf`](https://github.com/nerdy-pro/dxpdf), [`PyMuPDF`](https://github.com/pymupdf/PyMuPDF), [`Model Context Protocol`](https://github.com/modelcontextprotocol/python-sdk), [`LibreOffice`](https://www.libreoffice.org/), and [`uv`](https://github.com/astral-sh/uv).
- **License**: Released under the [MIT License](./LICENSE) · Release history in [`CHANGELOG.md`](./CHANGELOG.md).
