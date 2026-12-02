"""Template inspector for extracting fillable cover slots, table sections, and WPS diagnostics."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml.ns import qn

from .sanitizer import (
    get_cell_usable_width_emu,
    has_hard_page_break_before_first_table,
    is_red_color_hex,
)

# Matches Chinese/mixed labels (2..20 chars) or multi-word English labels followed by a colon,
# excluding URLs (http://) and numeric timestamps (10:30) and single-char footnotes (注：).
LABEL_RE = re.compile(
    r"((?:[A-Za-z][A-Za-z0-9_-]*(?: [A-Za-z0-9_-]+){1,3})"
    r"|(?:[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z0-9_-]{1,19}))[：:](?![/\\])"
)

_BLANK_SLOT_CHARS = " \t\r\n\u00a0\u3000_"


def _is_red_run(run: Any) -> bool:
    r_pr = run._r.find(qn("w:rPr"))
    if r_pr is None:
        return False
    col = r_pr.find(qn("w:color"))
    if col is None:
        return False
    return is_red_color_hex(col.get(qn("w:val")))


def _iter_cover_paragraphs(doc: Any) -> list[tuple[int, Any]]:
    """Return ``(paragraph_index, Paragraph)`` for top-level paragraphs before the first table."""
    body_el = doc.element.body
    cover_p_elements: set[Any] = set()
    for child in body_el:
        if child.tag == qn("w:tbl"):
            break
        if child.tag == qn("w:p"):
            cover_p_elements.add(child)

    result: list[tuple[int, Any]] = []
    for idx, para in enumerate(doc.paragraphs):
        if para._p in cover_p_elements:
            result.append((idx, para))
    return result


def _extract_cover_fields_from_paragraph(p_idx: int, paragraph: Any) -> list[dict[str, Any]]:
    """Parse one cover paragraph into structured label/value slots.

    Handles fragmented runs (e.g. ``['专', '业：', '     ']``), multi-slot lines
    (e.g. ``报告人：___ 学号：___ 班级：___``), and labels with or without underline runs.
    """
    raw_text = paragraph.text
    if "：" not in raw_text and ":" not in raw_text:
        return []

    runs = paragraph.runs
    fields: list[dict[str, Any]] = []

    if runs:
        # Coalesce adjacent runs by underline flag
        segments: list[tuple[bool, str]] = []
        for run in runs:
            is_ul = bool(run.underline)
            txt = run.text or ""
            if segments and segments[-1][0] == is_ul:
                segments[-1] = (is_ul, segments[-1][1] + txt)
            else:
                segments.append((is_ul, txt))

        # Handle legacy .doc templates where the colon is trapped at the start of an
        # underlined value run (e.g. ['学院', '：        '] instead of ['学院：', '        ']).
        for seg_idx in range(len(segments) - 1):
            is_ul, seg_text = segments[seg_idx]
            next_is_ul, next_text = segments[seg_idx + 1]
            if (not is_ul) and next_is_ul and next_text:
                if (
                    next_text[0] in ("：", ":")
                    and not next_text.startswith(("://", ":\\"))
                    and seg_text.rstrip()
                    and seg_text.rstrip()[-1] not in ("：", ":")
                ):
                    segments[seg_idx] = (False, seg_text + next_text[0])
                    segments[seg_idx + 1] = (True, next_text[1:])

        for seg_idx, (is_ul, seg_text) in enumerate(segments):
            if is_ul:
                continue
            matches = list(LABEL_RE.finditer(seg_text))
            for m_idx, match in enumerate(matches):
                label = match.group(1).strip()
                is_last_in_seg = m_idx == len(matches) - 1
                trailing_after_colon = (
                    seg_text[match.end() :]
                    if is_last_in_seg
                    else seg_text[match.end() : matches[m_idx + 1].start()]
                )

                has_underline = False
                if (
                    is_last_in_seg
                    and seg_idx + 1 < len(segments)
                    and segments[seg_idx + 1][0]
                    and trailing_after_colon.strip(_BLANK_SLOT_CHARS) == ""
                ):
                    raw_val = segments[seg_idx + 1][1]
                    has_underline = True
                else:
                    raw_val = trailing_after_colon

                cleaned_val = raw_val.strip(_BLANK_SLOT_CHARS)
                fields.append(
                    {
                        "label": label,
                        "current_value": cleaned_val,
                        "is_empty": cleaned_val == "",
                        "has_underline": has_underline,
                        "paragraph_index": p_idx,
                        "slot_index": len(fields),
                        "multi_slot_line": False,
                        "run_count": len(runs),
                        "raw_text": raw_text,
                    }
                )
    else:
        matches = list(LABEL_RE.finditer(raw_text))
        for m_idx, match in enumerate(matches):
            label = match.group(1).strip()
            end_pos = matches[m_idx + 1].start() if m_idx + 1 < len(matches) else len(raw_text)
            raw_val = raw_text[match.end() : end_pos]
            cleaned_val = raw_val.strip(_BLANK_SLOT_CHARS)
            fields.append(
                {
                    "label": label,
                    "current_value": cleaned_val,
                    "is_empty": cleaned_val == "",
                    "has_underline": False,
                    "paragraph_index": p_idx,
                    "slot_index": len(fields),
                    "multi_slot_line": False,
                    "run_count": 0,
                    "raw_text": raw_text,
                }
            )

    if len(fields) > 1:
        for item in fields:
            item["multi_slot_line"] = True

    return fields


def inspect_docx(docx_path: str | Path) -> dict[str, Any]:
    """Inspect a ``.docx`` template for cover fields, table slots, and WPS diagnostics.

    Args:
        docx_path: Path to an existing ``.docx`` file.

    Returns:
        JSON-serializable dictionary with keys:
        ``file``, ``cover_fields``, ``table_slots``, ``diagnostics``.
    """
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"DOCX file not found: {path}")

    doc = Document(str(path))
    cover_fields: list[dict[str, Any]] = []
    table_slots: list[dict[str, Any]] = []
    diagnostics: list[str] = []

    # 1. Scan cover paragraphs before first table
    for p_idx, para in _iter_cover_paragraphs(doc):
        cover_fields.extend(_extract_cover_fields_from_paragraph(p_idx, para))

    # 2. Check settings.xml for w:ulTrailSpace
    settings_el = doc.settings.element
    compat = settings_el.find(qn("w:compat"))
    has_ul_trail = compat is not None and compat.find(qn("w:ulTrailSpace")) is not None
    if not has_ul_trail:
        diagnostics.append(
            "Missing w:ulTrailSpace in settings.xml (underlined trailing spaces may collapse in WPS)"
        )

    # 3. Scan tables for fillable cells, headings, exact row heights, usable widths, and fixed layout
    for t_idx, tbl in enumerate(doc.tables):
        tbl_pr = tbl._tbl.find(qn("w:tblPr"))
        tbl_layout = tbl_pr.find(qn("w:tblLayout")) if tbl_pr is not None else None
        if tbl_layout is None or tbl_layout.get(qn("w:type")) != "fixed":
            diagnostics.append(
                f"Table {t_idx}: missing w:tblLayout='fixed' (WPS column drift risk)"
            )

        seen_tcs: set[Any] = set()
        for r_idx, row in enumerate(tbl.rows):
            tr_pr = row._tr.find(qn("w:trPr"))
            has_exact_height = False
            row_height_dxa: int | None = None
            if tr_pr is not None:
                tr_h = tr_pr.find(qn("w:trHeight"))
                if tr_h is not None:
                    if tr_h.get(qn("w:hRule")) == "exact":
                        has_exact_height = True
                    val_str = tr_h.get(qn("w:val"))
                    if val_str and val_str.isdigit():
                        row_height_dxa = int(val_str)

            unique_cells_in_row = []
            for c_idx, cell in enumerate(row.cells):
                tc_el = cell._tc
                if tc_el in seen_tcs:
                    continue
                seen_tcs.add(tc_el)
                unique_cells_in_row.append((c_idx, cell))

            is_single_cell_row = len(unique_cells_in_row) == 1

            for c_idx, cell in unique_cells_in_row:
                paras = cell.paragraphs
                heading = paras[0].text.strip() if paras else ""
                section_key = heading.rstrip("：: \t\u3000")

                red_hints: list[dict[str, Any]] = []
                non_red_body_lines: list[str] = []
                for p_i, p in enumerate(paras):
                    p_txt = p.text.strip()
                    has_red = any(_is_red_run(r) for r in p.runs)
                    if has_red and p_txt:
                        red_hints.append({"p_index": p_i, "text": p_txt})
                    elif p_i > 0 and p_txt:
                        non_red_body_lines.append(p_txt)

                is_empty_body = (
                    (not non_red_body_lines and not red_hints)
                    and (
                        heading == ""
                        or heading.endswith(("：", ":"))
                        or is_single_cell_row
                        or (row_height_dxa is not None and row_height_dxa >= 850)
                    )
                )
                fillable = bool(red_hints) or is_empty_body
                is_section_cell = fillable or heading.endswith(("：", ":"))

                if is_section_cell:
                    usable_cm = round(get_cell_usable_width_emu(tbl, cell) / 360000.0, 2)
                    table_slots.append(
                        {
                            "table_index": t_idx,
                            "row_index": r_idx,
                            "col_index": c_idx,
                            "heading": heading,
                            "section_key": section_key,
                            "fillable": fillable,
                            "is_empty_body": is_empty_body,
                            "red_hints": red_hints,
                            "has_exact_height": has_exact_height,
                            "usable_width_cm": usable_cm,
                        }
                    )

                if has_exact_height and (
                    fillable
                    or len(paras) >= 2
                    or len(cell.text.strip()) > 60
                    or bool(cell._tc.findall(f".//{qn('w:drawing')}"))
                ):
                    label_desc = heading or f"col {c_idx}"
                    diagnostics.append(
                        f"Table {t_idx} Row {r_idx} ({label_desc}): "
                        f"hRule='exact' will clip inserted text/images in WPS"
                    )

    # 4. Check hard page break between cover and first table
    has_cover, has_hard_break = has_hard_page_break_before_first_table(doc.element.body)
    if has_cover and not has_hard_break:
        diagnostics.append(
            "Missing hard page break between cover and first table "
            "(risk of first table leaking onto Page 1)"
        )

    return {
        "file": str(path),
        "cover_fields": cover_fields,
        "table_slots": table_slots,
        "diagnostics": diagnostics,
    }
