# Evaluation & Benchmarks

This document records the reproducible evaluation protocol and measured results for `docx-lab-plugin`.

> [!NOTE]
> **Environment & Caveats:** All timing measurements below were recorded on **macOS (`Darwin arm64`)**, **Python 3.12.14**, `docx-lab-plugin 0.1.0`, and `dxpdf 0.8.1`, without Microsoft Word, WPS Office, or LibreOffice installed. PDF conversion latency depends on local CPU, system font cache state, and image resolution. The structural and OOXML/WPS audit assertions (`12/12`) are deterministic across **Ubuntu, macOS, and Windows** and are verified continuously in [CI](./.github/workflows/ci.yml).

## Reproducing Locally

Run the full evaluation harness with a single command:

```bash
uv run --extra dev python eval/run_eval.py --check --out eval/results/latest.json
```

Passing `--check` exits with a non-zero status code if any case fails its structural preservation, 12-point OOXML/WPS audit, PDF validity, or robustness assertions.

## Evaluation Scenarios

| Case ID | What It Tests | Key Structural Hazards Covered |
| :--- | :--- | :--- |
| `institutional_lab_report` | End-to-end fill, WPS sanitization, 12-point audit, PDF export, and PNG rendering on [`examples/lab_report/`](./examples/lab_report/) | Fragmented cover runs, multi-slot cover row (`报告人 / 学号 / 班级`), missing cover page break, outer-thick/inner-thin borders (`12`/`4`), red instructional prompt hints, `hRule="exact"` clipping trap, different-first-page header + `PAGE` field footer |
| `complex_merged_stress` | Complex multi-table report with rich scientific/technical content | Merged cells (`gridSpan` + `vMerge`), native Word OMML math formula (`<m:oMath>`), side-by-side 2-column image comparison table, multi-page 22-row table with repeating `w:tblHeader`, `PAGE`/`NUMPAGES` footer |
| `edge_no_ref_jpeg_portrait` | Defensive edge-case coverage | Template with no reference body paragraph (style-DNA fallback), non-underlined colon-only cover label, tall portrait JPEG height cap (`<= 11.5 cm`), untouched long row carrying an `hRule="exact"` trap |
| `negative_robustness` | Error handling and strict validation gate | Corrupted non-ZIP `.docx` rejection (`0/12`), raw unsanitized template rejected by strict audit, missing image path raising `FileNotFoundError` |

## Latest Measured Results

Source artifact: [`eval/results/latest.json`](./eval/results/latest.json) (lower latency is better; higher audit score is better).

| Case ID | Audit (Before) | Audit (After) | PDF Engine | Valid PDF / Pages | Median PDF Latency (3 runs) | Status |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report` | `7/12` | **`12/12`** | `dxpdf` | Yes / 4 pages | **191.4 ms** (`290.1 / 191.4 / 180.2`) | PASS |
| `complex_merged_stress` | `7/12` | **`12/12`** | `dxpdf` | Yes / 3 pages | **130.1 ms** (`137.0 / 130.1 / 128.2`) | PASS |
| `edge_no_ref_jpeg_portrait` | — | **`12/12`** | `dxpdf` | Yes / 2 pages | **97.9 ms** (`100.4 / 97.0 / 97.9`) | PASS |
| `negative_robustness` | — | **3/3 checks** | — | — | — | PASS |

### Additional Verified Invariants (`institutional_lab_report`)

- **Header/footer OPC part preservation**: `True` (exact part count unchanged; zero phantom header/footer XML parts created).
- **Pre-fill diagnostic detection**: `4` real template hazards detected automatically by `inspect_docx()` before editing.
- **Filled elements**: `6/6` cover fields (including 3 independent underlines on the `报告人 / 学号 / 班级` line), `2/2` red-hint sections cleared and filled, `2/2` inline screenshots fitted cleanly to container width (`12.95 cm` inside `14.08 cm` usable cell width).
- **PNG preview rendering**: `4/4` pages rendered via PyMuPDF and visually inspected (see [`docs/assets/showcase/`](./docs/assets/showcase/)).

## Cross-Platform Test Suite

In addition to `eval/run_eval.py`, the repository maintains a full `pytest` suite covering unit, CLI, and MCP tool integration across **Ubuntu, macOS, and Windows**:

```bash
uv run --extra dev pytest -v
```

## Metric Definitions

The 12-point OOXML & WPS audit score is computed deterministically by [`src/docx_lab_plugin/auditor.py`](./src/docx_lab_plugin/auditor.py):

1. `xml_and_media_integrity`: All ZIP `.xml`/`.rels` members parse cleanly (with XXE entity resolution disabled) and contain zero dangling media relationships.
2. `wps_ul_trail_space`: `w:compat/w:ulTrailSpace` is enabled in `word/settings.xml`.
3. `cover_page_break`: Hard page break isolates the cover page from the first body table.
4. `table_fixed_layout`: Every table uses `w:tblLayout="fixed"` in strict `CT_TblPr` schema order with synced `tblGrid`/`tcW`.
5. `exact_row_height`: No `hRule="exact"` clipping trap remains on long/content rows.
6. `inline_images_only`: All inserted images use `wp:inline` (`anchor=0`).
7. `image_width_fit`: Every inline image fits strictly inside its enclosing cell or page usable width.
8. `unique_drawing_ids`: Every `wp:docPr` and `pic:cNvPr` node carries a globally unique ID.
9. `east_asia_font_coverage`: Explicit `w:eastAsia` font declarations cover >= 95% of non-empty text runs.
10. `no_residual_red_hints`: Zero unreplaced red instructional prompt hints remain.
11. `header_footer_integrity`: Existing headers, footers, page fields, and first-page settings remain valid.
12. `table_borders`: Table border definitions remain valid and structurally intact.
