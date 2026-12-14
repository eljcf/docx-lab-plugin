# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.2.0] - 2026-12-14

### Added
- **General editing (`edit_docx`, MCP `edit_docx_file`, CLI `edit`)**: `replace_text` (works across split runs, keeps formatting; regex, count, header/footer scope), `insert` (after/before a paragraph or table, at the end of a heading's section, at document start/end), `replace_paragraph`, `delete` (single or range), `set_cell`, `add_table_row`, `delete_table_row`, and `fill_form` (the previous lab-report filler). Operations are all-or-nothing.
- **Document creation (`create_docx`, MCP `create_docx_file`, CLI `create`)**: title, headings, paragraphs with `**bold**`/run formatting, nested bullet/numbered lists (real numbering definitions), tables (header row, column widths, merges), images with captions, code blocks, page breaks, header text and `{PAGE}`/`{NUMPAGES}` page numbers. A4 and Chinese typesetting defaults.
- Shared block renderer (`blocks.py`): inserted content copies pPr/rPr from neighbouring body text.

### Changed
- Compatibility handling now touches only edited parts: tables are fixed-layout only if their content changed, drawing IDs are renumbered only when duplicated, and untouched runs keep their inherited fonts.
- `inspect_docx` returns a compact outline (paragraph/table indices usable as edit locators) plus template `form` slots; WPS diagnostics removed.
- Clear errors for `.doc`/`.wps` binaries, non-ZIP files, Strict Open XML and `.docm`/`.dotx`; atomic saves; input is never overwritten without `overwrite=true`; illegal XML characters are stripped.
- Skill renamed to `skills/docx-lab` with a two-path workflow (modify / create) and no verification steps.

### Fixed
- `w:ulTrailSpace` was appended after `w:compatSetting`, violating the `CT_Compat` element order.
- Every run in the document got `宋体`/`Times New Roman` forced, overriding style-inherited fonts.
- All tables were forced to fixed layout and had `tblW`/`tcW` rewritten (percentage widths lost) even when untouched.
- All `wp:docPr` IDs and names were rewritten (`Picture N`), destroying shape/chart names.
- Rebuilding an un-underlined cover line deleted inline images/fields and duplicated hyperlink text.
- O(n²) cover-font detection.

### Removed
- `auditor.py` (12-point audit), `converter.py` (dxpdf/LibreOffice PDF and PyMuPDF previews), `eval/`, `BENCHMARKS.md`, example PDF/screenshots, and the `dxpdf`/`pymupdf` dependencies.

## [0.1.1] - 2026-12-02

### Fixed
- **Legacy `.doc` Colon-Inside-Underline Detection & Lifting (`inspector.py`, `patcher.py`)**: Cover fields whose colon is trapped at the start of an underlined run (e.g. `['学院', '：        ']`, `['报告人', '：    ']`) are now automatically discovered by `inspect_docx()` and lifted cleanly onto the preceding label run during `fill_docx_inplace()`.
- **Exact Cover Underline Width Preservation & Multi-Slot Rebalancing (`patcher.py`)**: Removed the hardcoded 10-space padding cap in `_format_padded_value()` and switched width measurement to visual character widths (`_visual_width()`), preserving wide institutional cover underlines (e.g. 44-space slots) verbatim. Multi-slot cover lines (e.g. `报告人 / 学号 / 班级`) now absorb overflow from tight slots (such as 10-digit student IDs) out of roomier sibling slots so the right edge remains aligned.
- **Native Cover Font Inheritance (`patcher.py`)**: Replaced the hardcoded `"黑体"` fallback on filled cover runs with `_detect_cover_east_asia_font()` (paragraph runs → sibling cover runs → `styles.xml` `docDefaults`/`Normal` → `"宋体"` matching `sanitize_for_wps()`), eliminating mixed 黑体/宋体 cover typography.
- **WPS Phantom Blank Page 2 Elimination (`sanitizer.py`)**: Replaced trailing `<w:br w:type="page"/>` cover page breaks with a schema-ordered `nextPage` section break (`w:pPr/w:sectPr/w:type="nextPage"`, keeping `w:titlePg` on the cover section only and stripping it from Section 2), eliminating phantom blank Page 2 in WPS Office on full-page covers with multi-page tables while keeping full header/footer fidelity and `dxpdf` cover isolation.
- **Body Style DNA & Subheading Pagination (`patcher.py`)**: Stripped `w:numPr` when cloning body paragraph style DNA so numbered reference cells never leak auto-numbering onto filled paragraphs, and set `keep_with_next=True` on `subheading` blocks to prevent orphan subheadings.

## [0.1.0] - 2026-12-01

### Added
- **OOXML Template Inspector (`inspect_docx`)**: Automatic discovery of cover fields (including fragmented runs and multi-slot lines), fillable table sections, red instructional prompt hints, cell inner widths, and WPS layout diagnostics.
- **In-Place OOXML Patcher (`fill_docx_inplace`)**: Style-DNA cloning from existing body paragraphs, run-preserving cover underline patching, WPS-native shaded code blocks, and pure-Python PNG/JPEG/GIF/BMP sizing with container-fitted inline images and glued captions.
- **WPS Office 7-Point Sanitizer (`sanitize_for_wps`)**: Automatic `w:ulTrailSpace`, hard cover page break, schema-ordered `w:tblLayout="fixed"` with merged-cell-safe width sync, `hRule="exact"` relaxation, tail `w:cantSplit` protection, globally unique `wp:docPr`/`pic:cNvPr` IDs, and explicit `w:eastAsia` fonts.
- **12-Point OOXML & WPS Auditor (`audit_docx`)**: Hardened ZIP/XML integrity verification (`resolve_entities=False, no_network=True`) across 12 fidelity and compatibility invariants.
- **Word-Free PDF Conversion (`convert_to_pdf` & `render_pdf_pages`)**: Primary Rust+Skia (`dxpdf`) engine with automatic cross-platform LibreOffice headless fallback and optional PyMuPDF PNG page preview rendering.
- **CLI, FastMCP Server & Antigravity Plugin Bundle**: `docx-lab` CLI (`inspect`, `fill`, `audit`, `pdf`), `docx-lab-mcp` FastMCP stdio server (compatible with `mcp` v1 and v2), `plugin.json`, `mcp_config.json`, and `skills/lab-report-docx/SKILL.md`.
- **Runnable Examples, Reproducible Evaluation & Cross-Platform CI**: Bundled `examples/lab_report/`, `eval/run_eval.py`, `BENCHMARKS.md`, bilingual documentation (`README.md` / `README_EN.md`), and Ubuntu/macOS/Windows GitHub Actions CI.
