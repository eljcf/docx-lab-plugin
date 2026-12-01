# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0] - 2026-12-01

### Added
- **OOXML Template Inspector (`inspect_docx`)**: Automatic discovery of cover fields (including fragmented runs and multi-slot lines), fillable table sections, red instructional prompt hints, cell inner widths, and WPS layout diagnostics.
- **In-Place OOXML Patcher (`fill_docx_inplace`)**: Style-DNA cloning from existing body paragraphs, run-preserving cover underline patching, WPS-native shaded code blocks, and pure-Python PNG/JPEG/GIF/BMP sizing with container-fitted inline images and glued captions.
- **WPS Office 7-Point Sanitizer (`sanitize_for_wps`)**: Automatic `w:ulTrailSpace`, hard cover page break, schema-ordered `w:tblLayout="fixed"` with merged-cell-safe width sync, `hRule="exact"` relaxation, tail `w:cantSplit` protection, globally unique `wp:docPr`/`pic:cNvPr` IDs, and explicit `w:eastAsia` fonts.
- **12-Point OOXML & WPS Auditor (`audit_docx`)**: Hardened ZIP/XML integrity verification (`resolve_entities=False, no_network=True`) across 12 fidelity and compatibility invariants.
- **Word-Free PDF Conversion (`convert_to_pdf` & `render_pdf_pages`)**: Primary Rust+Skia (`dxpdf`) engine with automatic cross-platform LibreOffice headless fallback and optional PyMuPDF PNG page preview rendering.
- **CLI, FastMCP Server & Antigravity Plugin Bundle**: `docx-lab` CLI (`inspect`, `fill`, `audit`, `pdf`), `docx-lab-mcp` FastMCP stdio server (compatible with `mcp` v1 and v2), `plugin.json`, `mcp_config.json`, and `skills/lab-report-docx/SKILL.md`.
- **Runnable Examples, Reproducible Evaluation & Cross-Platform CI**: Bundled `examples/lab_report/`, `eval/run_eval.py`, `BENCHMARKS.md`, bilingual documentation (`README.md` / `README_zh-CN.md`), and Ubuntu/macOS/Windows GitHub Actions CI.
