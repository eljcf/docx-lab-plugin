"""In-place OOXML template patcher preserving original styles, underlines, borders, and headers."""

from __future__ import annotations

import copy
import struct
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt, RGBColor

from .inspector import LABEL_RE
from .sanitizer import (
    DEFAULT_KEEP_TOGETHER_KEYWORDS,
    P_PR_ORDER,
    ensure_run_fonts,
    get_cell_usable_width_emu,
    insert_in_schema_order,
    is_red_color_hex,
    sanitize_for_wps,
    set_run_fonts_wps_safe,
)

_BLANK_SLOT_CHARS = " \t\r\n\u00a0\u3000_"
_PREFERRED_DNA_HEADINGS = ("原理", "目的", "要求", "内容", "环境", "概述", "简介")
_SKIP_DNA_HEADINGS = ("批阅", "签字", "评语", "备注", "成绩")

# JPEG Start-Of-Frame markers that contain width/height metadata
_JPEG_SOF_MARKERS: frozenset[int] = frozenset(
    {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}
)
# JPEG standalone markers without a 2-byte length field
_JPEG_STANDALONE_MARKERS: frozenset[int] = frozenset(
    {0x01, 0xD0, 0xD1, 0xD2, 0xD3, 0xD4, 0xD5, 0xD6, 0xD7, 0xD8}
)


def read_image_size(path: str | Path) -> tuple[int, int]:
    """Read pixel ``(width, height)`` of PNG, JPEG, GIF, or BMP images in pure Python.

    No Pillow dependency is required.
    """
    img_path = Path(path)
    if not img_path.is_file():
        raise FileNotFoundError(f"Image file not found: {img_path}")

    data = img_path.read_bytes()
    size = len(data)

    # PNG: 8-byte signature + IHDR length(4) + 'IHDR'(4) + width(4) + height(4)
    if size >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        width, height = struct.unpack(">II", data[16:24])
        if width > 0 and height > 0:
            return width, height
        raise ValueError(f"Invalid PNG dimensions in {img_path}")

    # JPEG: SOI (FF D8) followed by marker segments until SOF
    if size >= 4 and data[:2] == b"\xff\xd8":
        offset = 2
        while offset < size:
            # Skip any non-marker or padding bytes until 0xFF
            while offset < size and data[offset] != 0xFF:
                offset += 1
            while offset < size and data[offset] == 0xFF:
                offset += 1
            if offset >= size:
                break
            marker = data[offset]
            offset += 1

            if marker in (0xD9, 0xDA):  # EOI or SOS
                break
            if marker in _JPEG_STANDALONE_MARKERS:
                continue

            if offset + 2 > size:
                break
            seg_len = struct.unpack(">H", data[offset : offset + 2])[0]
            if seg_len < 2 or offset + seg_len > size:
                break

            if marker in _JPEG_SOF_MARKERS:
                if offset + 7 > size:
                    break
                # Layout after 2-byte length: 1 byte precision, 2 bytes height, 2 bytes width
                height, width = struct.unpack(">HH", data[offset + 3 : offset + 7])
                if width > 0 and height > 0:
                    return width, height
                raise ValueError(f"Invalid JPEG dimensions in {img_path}")

            offset += seg_len
        raise ValueError(f"Could not find SOF dimensions in JPEG file: {img_path}")

    # GIF: 'GIF87a' or 'GIF89a'
    if size >= 10 and data[:6] in (b"GIF87a", b"GIF89a"):
        width, height = struct.unpack("<HH", data[6:10])
        if width > 0 and height > 0:
            return width, height

    # BMP: 'BM'
    if size >= 26 and data[:2] == b"BM":
        width, height = struct.unpack("<ii", data[18:26])
        if width > 0 and abs(height) > 0:
            return width, abs(height)

    raise ValueError(f"Unsupported or corrupted image format (expected PNG/JPEG): {img_path}")


def _is_red_run(run: Any) -> bool:
    r_pr = run._r.find(qn("w:rPr"))
    if r_pr is None:
        return False
    col = r_pr.find(qn("w:color"))
    if col is None:
        return False
    return is_red_color_hex(col.get(qn("w:val")))


def _is_red_paragraph(paragraph: Any) -> bool:
    return any(_is_red_run(r) for r in paragraph.runs)


def _visual_width(text: str) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in text)


def _format_padded_value(val: str, target_vis_len: int, *, min_pad: int = 2) -> str:
    """Center ``val`` inside an underline slot preserving ``target_vis_len`` visual spaces."""
    vis_len = _visual_width(val)
    rem = target_vis_len - vis_len
    if rem >= 2 * min_pad:
        left_pad = rem // 2
        right_pad = rem - left_pad
    else:
        left_pad = min_pad
        right_pad = min_pad
    return (" " * left_pad) + val + (" " * right_pad)


def _get_explicit_east_asia(r_pr: Any | None) -> str | None:
    if r_pr is None:
        return None
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        return None
    ea = r_fonts.get(qn("w:eastAsia"))
    return ea.strip() if ea and ea.strip() else None


def _detect_cover_east_asia_font(doc: Any, paragraph: Any) -> str:
    """Resolve the cover page's native East Asian font to avoid mixed-font cover runs.

    Search priority:
    1. Explicit ``w:eastAsia`` on any run in ``paragraph``.
    2. Explicit ``w:eastAsia`` on other cover paragraphs (preferring field-sized runs).
    3. ``styles.xml`` ``docDefaults`` or ``Normal`` paragraph style ``w:eastAsia``.
    4. ``"宋体"`` (matching :func:`sanitize_for_wps` default so untouched and filled runs agree).
    """
    for run in paragraph.runs:
        ea = _get_explicit_east_asia(run._r.find(qn("w:rPr")))
        if ea:
            return ea

    for cover_p in _iter_cover_paragraphs(doc):
        if cover_p._p is paragraph._p:
            continue
        if "：" not in cover_p.text and ":" not in cover_p.text:
            continue
        for run in cover_p.runs:
            ea = _get_explicit_east_asia(run._r.find(qn("w:rPr")))
            if ea:
                return ea

    styles_el = getattr(getattr(doc, "styles", None), "element", None)
    if styles_el is not None:
        doc_def_rpr = styles_el.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}")
        ea = _get_explicit_east_asia(doc_def_rpr)
        if ea:
            return ea
        for style_el in styles_el.findall(qn("w:style")):
            if style_el.get(qn("w:type")) == "paragraph" and style_el.get(qn("w:default")) in ("1", "true"):
                ea = _get_explicit_east_asia(style_el.find(qn("w:rPr")))
                if ea:
                    return ea

    return "宋体"


def _clear_red_color_if_present(r_pr: Any) -> None:
    if r_pr is None:
        return
    col = r_pr.find(qn("w:color"))
    if col is not None and is_red_color_hex(col.get(qn("w:val"))):
        r_pr.remove(col)


def _iter_cover_paragraphs(doc: Any) -> list[Any]:
    """Return top-level cover paragraphs appearing before the first table."""
    body_el = doc.element.body
    cover_p_elements: set[Any] = set()
    for child in body_el:
        if child.tag == qn("w:tbl"):
            break
        if child.tag == qn("w:p"):
            cover_p_elements.add(child)
    return [p for p in doc.paragraphs if p._p in cover_p_elements]


def _patch_cover_paragraph_inplace(
    paragraph: Any,
    field_values: dict[str, str],
    *,
    cover_east_asia: str = "宋体",
) -> list[str]:
    """Surgically fill cover label+value slots in a single paragraph without losing formatting.

    Handles:
    - Fragmented label runs (e.g. ``['专', '业：', '     ']``)
    - Legacy ``.doc`` colons trapped inside underlined runs (e.g. ``['学院', '：     ']``)
    - Multi-slot lines (e.g. ``报告人：___ 学号：___ 班级：___``) with right-edge width rebalancing
    - Exact visual underline width preservation (no arbitrary 10-space cap)
    - Native cover font inheritance (no hardcoded font mismatch)
    - Labels without existing underline runs (cleanly inserts underlined value runs)

    Returns:
        List of label names filled in this paragraph.
    """
    runs = paragraph.runs
    if not runs:
        return []

    filled: list[str] = []
    has_any_underline = any(bool(r.underline) for r in runs)

    if has_any_underline:
        # Pass 1: Scan runs to discover all matched (label, ul_group, orig_vis_len) slots.
        # Also handles colons trapped at the start of an underlined run (legacy .doc conversion).
        active_label: str | None = None
        label_buffer = ""
        last_non_ul_idx: int | None = None
        matched_slots: list[dict[str, Any]] = []

        i = 0
        while i < len(runs):
            r = runs[i]
            if not bool(r.underline):
                label_buffer += r.text or ""
                if (r.text or "") != "":
                    last_non_ul_idx = i
                elif last_non_ul_idx is None:
                    last_non_ul_idx = i
                matches = list(LABEL_RE.finditer(label_buffer))
                if matches:
                    last_match = matches[-1]
                    trailing = label_buffer[last_match.end() :]
                    if trailing.strip(_BLANK_SLOT_CHARS) == "":
                        cand = last_match.group(1).strip()
                        active_label = cand if cand in field_values else None
                i += 1
            else:
                ul_group = [i]
                j = i + 1
                while j < len(runs) and bool(runs[j].underline):
                    ul_group.append(j)
                    j += 1

                colon_lift_run_idx: int | None = None
                colon_target_idx: int | None = None
                if active_label is None and label_buffer.rstrip():
                    # Check if the underlined group starts with a trapped colon belonging to the label
                    first_nonempty_ul = next(
                        (k for k in ul_group if (runs[k].text or "") != ""),
                        None,
                    )
                    if first_nonempty_ul is not None:
                        ul_txt = runs[first_nonempty_ul].text or ""
                        if (
                            ul_txt[0] in ("：", ":")
                            and not ul_txt.startswith(("://", ":\\"))
                            and label_buffer.rstrip()[-1] not in ("：", ":")
                        ):
                            combined = label_buffer + ul_txt[0]
                            matches = list(LABEL_RE.finditer(combined))
                            if matches:
                                last_match = matches[-1]
                                if combined[last_match.end() :].strip(_BLANK_SLOT_CHARS) == "":
                                    cand = last_match.group(1).strip()
                                    if cand in field_values and last_non_ul_idx is not None:
                                        active_label = cand
                                        colon_lift_run_idx = first_nonempty_ul
                                        colon_target_idx = last_non_ul_idx

                if active_label is not None and active_label in field_values:
                    # Lift trapped colon out of underlined run onto the label run
                    if colon_lift_run_idx is not None and colon_target_idx is not None:
                        lifted_txt = runs[colon_lift_run_idx].text or ""
                        runs[colon_target_idx].text = (runs[colon_target_idx].text or "") + lifted_txt[0]
                        runs[colon_lift_run_idx].text = lifted_txt[1:]

                    orig_vis_len = sum(_visual_width(runs[k].text or "") for k in ul_group)
                    matched_slots.append(
                        {
                            "label": active_label,
                            "val": str(field_values[active_label]),
                            "ul_group": ul_group,
                            "orig_vis_len": orig_vis_len,
                        }
                    )
                    active_label = None
                    label_buffer = ""
                else:
                    # Unmatched underline slot: reset label buffer so later slots on the same
                    # multi-slot line parse cleanly without stale text from an earlier label.
                    label_buffer = ""
                i = j

        # Pass 2: Compute exact target visual widths; on multi-slot lines rebalance any overflow
        # from tight slots (e.g. 10-digit student ID) into excess padding of roomier sibling slots.
        is_multi_slot = len(matched_slots) > 1 or (
            len(matched_slots) == 1 and len(LABEL_RE.findall(paragraph.text)) > 1
        )
        min_pad = 1 if is_multi_slot else 2

        for slot in matched_slots:
            vis = _visual_width(slot["val"])
            slot["vis_len"] = vis
            slot["min_vis_len"] = vis + 2 * min_pad
            slot["target_vis_len"] = max(slot["orig_vis_len"], slot["min_vis_len"])
            slot["overflow"] = max(0, slot["target_vis_len"] - slot["orig_vis_len"])

        total_overflow = sum(s["overflow"] for s in matched_slots)
        if total_overflow > 0 and len(matched_slots) > 1:
            # Absorb overflow from sibling slots that have spare padding beyond their minimum
            donors = sorted(
                (s for s in matched_slots if s["target_vis_len"] > s["min_vis_len"]),
                key=lambda s: s["target_vis_len"] - s["min_vis_len"],
                reverse=True,
            )
            remaining = total_overflow
            for donor in donors:
                if remaining <= 0:
                    break
                slack = donor["target_vis_len"] - donor["min_vis_len"]
                take = min(slack, remaining)
                donor["target_vis_len"] -= take
                remaining -= take

        for slot in matched_slots:
            ul_group = slot["ul_group"]
            first_ul = runs[ul_group[0]]
            first_ul.text = _format_padded_value(
                slot["val"],
                slot["target_vis_len"],
                min_pad=min_pad,
            )
            ensure_run_fonts(
                first_ul._r,
                default_east_asia=cover_east_asia,
                default_ascii="Times New Roman",
            )
            for k in ul_group[1:]:
                runs[k].text = ""
            filled.append(slot["label"])

        # Handle trailing label at end of paragraph that had no underline run after it
        if active_label is not None and active_label in field_values:
            val = str(field_values[active_label])
            if last_non_ul_idx is not None:
                tail_run = runs[last_non_ul_idx]
                tail_txt = tail_run.text or ""
                # Strip trailing placeholder underscores/spaces after colon
                colon_pos = max(tail_txt.rfind("："), tail_txt.rfind(":"))
                if colon_pos >= 0 and tail_txt[colon_pos + 1 :].strip(_BLANK_SLOT_CHARS) == "":
                    tail_run.text = tail_txt[: colon_pos + 1]
                ref_r_pr = tail_run._r.find(qn("w:rPr"))
            else:
                ref_r_pr = runs[-1]._r.find(qn("w:rPr"))

            new_r = paragraph.add_run(f"  {val}  ")
            if ref_r_pr is not None:
                cloned = copy.deepcopy(ref_r_pr)
                _clear_red_color_if_present(cloned)
                new_r._r.insert(0, cloned)
            new_r.underline = True
            ensure_run_fonts(
                new_r._r,
                default_east_asia=cover_east_asia,
                default_ascii="Times New Roman",
            )
            filled.append(active_label)

        return filled

    # Paragraph has NO underline runs at all: check whether any known label exists
    full_text = paragraph.text
    matches = list(LABEL_RE.finditer(full_text))
    if not matches:
        return []
    matched_known = [m for m in matches if m.group(1).strip() in field_values]
    if not matched_known:
        return []

    # Preserve paragraph pPr and clone rPr from first non-empty run
    ref_r_pr = None
    for r in runs:
        if (r.text or "").strip():
            cand_r_pr = r._r.find(qn("w:rPr"))
            if cand_r_pr is not None:
                ref_r_pr = copy.deepcopy(cand_r_pr)
                _clear_red_color_if_present(ref_r_pr)
                break
    if ref_r_pr is None:
        cand_r_pr = runs[0]._r.find(qn("w:rPr"))
        if cand_r_pr is not None:
            ref_r_pr = copy.deepcopy(cand_r_pr)
            _clear_red_color_if_present(ref_r_pr)

    # Remove existing runs cleanly while preserving pPr
    for r in list(runs):
        parent = r._r.getparent()
        if parent is not None:
            parent.remove(r._r)

    def _append_styled_run(text: str, *, underline: bool = False) -> None:
        if not text:
            return
        nr = paragraph.add_run(text)
        if ref_r_pr is not None:
            nr._r.insert(0, copy.deepcopy(ref_r_pr))
        if underline:
            nr.underline = True
        ensure_run_fonts(
            nr._r,
            default_east_asia=cover_east_asia,
            default_ascii="Times New Roman",
        )

    # Prefix before first label
    if matches[0].start() > 0:
        _append_styled_run(full_text[: matches[0].start()], underline=False)

    for m_idx, match in enumerate(matches):
        label = match.group(1).strip()
        label_with_colon = match.group(0)
        next_start = matches[m_idx + 1].start() if m_idx + 1 < len(matches) else len(full_text)
        slot_tail = full_text[match.end() : next_start]

        _append_styled_run(label_with_colon, underline=False)
        if label in field_values:
            val = str(field_values[label])
            _append_styled_run(f"  {val}  ", underline=True)
            if m_idx + 1 < len(matches):
                _append_styled_run(" ", underline=False)
            filled.append(label)
        else:
            _append_styled_run(slot_tail, underline=False)

    return filled


def _clone_clean_dna(ref_p: Any) -> tuple[Any | None, Any | None]:
    p_pr = ref_p._p.find(qn("w:pPr"))
    cloned_p_pr = None
    if p_pr is not None:
        cloned_p_pr = copy.deepcopy(p_pr)
        for tag in ("w:pageBreakBefore", "w:keepNext", "w:sectPr", "w:numPr"):
            el = cloned_p_pr.find(qn(tag))
            if el is not None:
                cloned_p_pr.remove(el)

    cloned_r_pr = None
    for run in ref_p.runs:
        if not (run.text or "").strip() or _is_red_run(run):
            continue
        r_pr = run._r.find(qn("w:rPr"))
        if r_pr is not None:
            cloned_r_pr = copy.deepcopy(r_pr)
            for tag in ("w:color", "w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:highlight"):
                el = cloned_r_pr.find(qn(tag))
                if el is not None:
                    cloned_r_pr.remove(el)
            break
    return cloned_p_pr, cloned_r_pr


def extract_body_style_dna(table: Any) -> tuple[Any | None, Any | None]:
    """Clone ``<w:pPr>`` and ``<w:rPr>`` from an existing non-red body paragraph in ``table``.

    Returns ``(None, None)`` if no reference body paragraph exists so callers can apply
    clean Songti / Times New Roman 10.5pt defaults.
    """
    candidates_preferred: list[Any] = []
    candidates_fallback: list[Any] = []
    seen_tcs: set[Any] = set()

    for row in table.rows:
        for cell in row.cells:
            tc_el = cell._tc
            if tc_el in seen_tcs:
                continue
            seen_tcs.add(tc_el)
            paras = cell.paragraphs
            if len(paras) < 2:
                continue
            heading = paras[0].text.strip()
            if any(skip in heading for skip in _SKIP_DNA_HEADINGS):
                continue

            body_p = None
            for cand_p in paras[1:]:
                if cand_p.text.strip() and not _is_red_paragraph(cand_p):
                    body_p = cand_p
                    break
            if body_p is None:
                continue

            if any(pref in heading for pref in _PREFERRED_DNA_HEADINGS):
                candidates_preferred.append(body_p)
            else:
                candidates_fallback.append(body_p)

    for ref_p in candidates_preferred + candidates_fallback:
        p_pr, r_pr = _clone_clean_dna(ref_p)
        if p_pr is not None or r_pr is not None:
            return p_pr, r_pr
    return None, None


def _insert_cloned_paragraph(
    cell: Any,
    text: str,
    ref_p_pr: Any | None,
    ref_r_pr: Any | None,
    *,
    bold_override: bool = False,
    indent_zero: bool = False,
    space_before_pt: float | None = None,
    space_after_pt: float | None = None,
) -> Any:
    p = cell.add_paragraph()
    if ref_p_pr is not None:
        existing_p_pr = p._p.find(qn("w:pPr"))
        if existing_p_pr is not None:
            p._p.remove(existing_p_pr)
        p._p.insert(0, copy.deepcopy(ref_p_pr))
    else:
        p.paragraph_format.first_line_indent = Cm(0.74)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.35

    if indent_zero:
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.35)
    if space_before_pt is not None:
        p.paragraph_format.space_before = Pt(space_before_pt)
    if space_after_pt is not None:
        p.paragraph_format.space_after = Pt(space_after_pt)

    run = p.add_run(text)
    if ref_r_pr is not None:
        existing_r_pr = run._r.find(qn("w:rPr"))
        if existing_r_pr is not None:
            run._r.remove(existing_r_pr)
        run._r.insert(0, copy.deepcopy(ref_r_pr))
        ensure_run_fonts(run._r, default_east_asia="宋体", default_ascii="Times New Roman")
        if bold_override:
            run.bold = True
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    else:
        set_run_fonts_wps_safe(
            run,
            east_asia="宋体",
            ascii_font="Times New Roman",
            size_pt=10.5,
            bold=bold_override if bold_override else None,
            color=RGBColor(0x00, 0x00, 0x00),
        )
    return p


def _insert_code_block_paragraph(cell: Any, code_text: str) -> Any:
    """Insert a WPS-native shaded code block using ``w:pBdr`` + ``w:shd`` (no nested tables)."""
    p = cell.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.right_indent = Cm(0.4)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15

    p_pr = p._p.get_or_add_pPr()
    p_bdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="18" w:space="8" w:color="3B82F6"/>'
        f'  <w:top w:val="single" w:sz="4" w:space="4" w:color="E5E7EB"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="4" w:color="E5E7EB"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="8" w:color="E5E7EB"/>'
        f"</w:pBdr>"
    )
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F3F4F6"/>')
    insert_in_schema_order(p_pr, p_bdr, P_PR_ORDER)
    insert_in_schema_order(p_pr, shd, P_PR_ORDER)

    normalized_code = code_text.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized_code.split("\n")
    for idx, line in enumerate(lines):
        # Clean left padding keeps text separated from the left border in dxpdf and WPS
        r = p.add_run("  " + line)
        set_run_fonts_wps_safe(
            r,
            east_asia="宋体",
            ascii_font="Consolas",
            size_pt=9.5,
            color=RGBColor(0x1F, 0x29, 0x37),
        )
        if idx < len(lines) - 1:
            r.add_break()
    return p


def _resolve_image_path(raw_path: str | Path, template_dir: Path) -> Path:
    """Resolve an image path across POSIX and Windows-style backslash separators."""
    raw_str = str(raw_path)
    primary = Path(raw_path)
    candidates: list[Path] = [primary]
    if not primary.is_absolute():
        candidates.append(template_dir / primary)

    if "\\" in raw_str:
        normalized = Path(raw_str.replace("\\", "/"))
        candidates.append(normalized)
        if not normalized.is_absolute():
            candidates.append(template_dir / normalized)

    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(f"Image file not found: {primary}")


def _insert_wps_safe_image(
    table: Any,
    cell: Any,
    img_path: Path,
    caption: str = "",
    max_width_ratio: float = 0.92,
) -> None:
    """Insert a centered ``wp:inline`` image fitted strictly within cell usable width."""
    usable_emu = get_cell_usable_width_emu(table, cell)
    px_w, px_h = read_image_size(img_path)

    ratio = max(0.1, min(1.0, float(max_width_ratio)))
    target_w_emu = int(usable_emu * ratio)
    target_h_emu = int(target_w_emu * (px_h / px_w))

    # Cap max height at 11.5 cm so an image never overflows a page inside a table cell
    max_h_emu = int(Cm(11.5))
    if target_h_emu > max_h_emu:
        scale = max_h_emu / target_h_emu
        target_h_emu = max_h_emu
        target_w_emu = int(target_w_emu * scale)

    target_w_emu = min(target_w_emu, usable_emu)

    p_img = cell.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Cm(0)
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True

    run_img = p_img.add_run()
    run_img.add_picture(str(img_path), width=Emu(target_w_emu), height=Emu(target_h_emu))

    if caption:
        p_cap = cell.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.first_line_indent = Cm(0)
        p_cap.paragraph_format.space_before = Pt(2)
        p_cap.paragraph_format.space_after = Pt(8)
        rc = p_cap.add_run(caption)
        set_run_fonts_wps_safe(
            rc,
            east_asia="宋体",
            ascii_font="Times New Roman",
            size_pt=9.5,
            color=RGBColor(0x37, 0x41, 0x51),
        )


def _strip_trailing_red_runs_from_heading(heading_p: Any) -> None:
    """If a cell's heading paragraph has appended red instructional hint runs, remove only those."""
    runs = heading_p.runs
    if not runs:
        return
    has_non_red = any((r.text or "").strip() and not _is_red_run(r) for r in runs)
    if not has_non_red:
        return
    for r in list(runs):
        if _is_red_run(r):
            parent = r._r.getparent()
            if parent is not None:
                parent.remove(r._r)


def fill_docx_inplace(
    template_path: str | Path,
    payload: dict[str, Any],
    output_path: str | Path,
    *,
    sanitize_wps: bool = True,
) -> dict[str, Any]:
    """Fill an existing ``.docx`` template in-place while preserving its visual identity.

    Args:
        template_path: Path to the source ``.docx`` template.
        payload: Structured dictionary containing ``cover_fields``, ``sections``, and
            optional ``keep_together_headings``.
        output_path: Destination ``.docx`` path (parent directories are created automatically).
        sanitize_wps: Whether to run :func:`sanitize_for_wps` before saving.

    Returns:
        Summary dictionary:
        ``{"output_path": str, "filled_cover_fields": list[str],
        "filled_sections": list[str], "images_inserted": int, "sanitized": bool}``.
    """
    src = Path(template_path)
    if not src.is_file():
        raise FileNotFoundError(f"Template DOCX not found: {src}")

    dst = Path(output_path)
    doc = Document(str(src))

    # Normalize cover_fields keys (strip trailing colons/whitespace)
    raw_cover = payload.get("cover_fields") or {}
    cover_fields: dict[str, str] = {
        str(k).strip().rstrip("：:"): str(v) for k, v in raw_cover.items()
    }

    # Normalize sections keys (strip trailing colons/whitespace)
    raw_sections = payload.get("sections") or {}
    sections: dict[str, list[dict[str, Any]]] = {
        str(k).strip().rstrip("：:"): list(v) for k, v in raw_sections.items()
    }

    # Normalize keep_together_headings
    if "keep_together_headings" in payload and payload["keep_together_headings"] is not None:
        keep_together_headings = [
            str(h).strip().rstrip("：:") for h in payload["keep_together_headings"] if str(h).strip()
        ]
    else:
        keep_together_headings = list(DEFAULT_KEEP_TOGETHER_KEYWORDS)

    # 1. Patch cover page fields in-place
    filled_cover_fields: list[str] = []
    if cover_fields:
        for para in _iter_cover_paragraphs(doc):
            cover_ea = _detect_cover_east_asia_font(doc, para)
            newly_filled = _patch_cover_paragraph_inplace(
                para,
                cover_fields,
                cover_east_asia=cover_ea,
            )
            for label in newly_filled:
                if label not in filled_cover_fields:
                    filled_cover_fields.append(label)

    # 2. Fill target table sections & clear red prompt hints
    filled_sections: list[str] = []
    images_inserted = 0
    dynamic_rows: set[tuple[int, int]] = set()
    keep_together_rows: set[tuple[int, int]] = set()

    for t_idx, table in enumerate(doc.tables):
        ref_p_pr, ref_r_pr = extract_body_style_dna(table)
        seen_tcs: set[Any] = set()

        for r_idx, row in enumerate(table.rows):
            for cell in row.cells:
                tc_el = cell._tc
                if tc_el in seen_tcs:
                    continue
                seen_tcs.add(tc_el)

                heading_text = cell.paragraphs[0].text.strip() if cell.paragraphs else ""
                section_key = heading_text.rstrip("：: \t\u3000")

                if heading_text and any(kh in heading_text for kh in keep_together_headings):
                    keep_together_rows.add((t_idx, r_idx))

                matched_key: str | None = None
                if section_key in sections:
                    matched_key = section_key
                elif heading_text in sections:
                    matched_key = heading_text

                if matched_key is None:
                    continue

                dynamic_rows.add((t_idx, r_idx))
                keep_together_rows.discard((t_idx, r_idx))

                # Preserve heading paragraph (paragraph 0), clear trailing red hints & body paragraphs
                if cell.paragraphs:
                    _strip_trailing_red_runs_from_heading(cell.paragraphs[0])
                    for extra_p in list(cell.paragraphs[1:]):
                        parent = extra_p._element.getparent()
                        if parent is not None:
                            parent.remove(extra_p._element)

                for item in sections[matched_key]:
                    if not isinstance(item, dict):
                        raise ValueError(
                            f"Section '{matched_key}' items must be dicts, got {type(item).__name__}"
                        )
                    kind = str(item.get("type", "paragraph")).strip().lower()
                    if kind == "subheading":
                        sub_p = _insert_cloned_paragraph(
                            cell,
                            str(item.get("text", "")),
                            ref_p_pr,
                            ref_r_pr,
                            bold_override=True,
                            indent_zero=True,
                            space_before_pt=6,
                            space_after_pt=3,
                        )
                        sub_p.paragraph_format.keep_with_next = True
                    elif kind == "paragraph":
                        _insert_cloned_paragraph(
                            cell,
                            str(item.get("text", "")),
                            ref_p_pr,
                            ref_r_pr,
                        )
                    elif kind == "code":
                        _insert_code_block_paragraph(cell, str(item.get("text", "")))
                    elif kind == "image":
                        raw_img = item.get("path")
                        if not raw_img:
                            raise ValueError(f"Image block in section '{matched_key}' missing 'path'")
                        resolved_img = _resolve_image_path(raw_img, src.parent)
                        _insert_wps_safe_image(
                            table,
                            cell,
                            resolved_img,
                            caption=str(item.get("caption", "")),
                            max_width_ratio=float(item.get("max_width_ratio", 0.92)),
                        )
                        images_inserted += 1
                    else:
                        raise ValueError(
                            f"Unsupported block type {kind!r} in section '{matched_key}'. "
                            "Expected one of: 'subheading', 'paragraph', 'code', 'image'."
                        )

                if matched_key not in filled_sections:
                    filled_sections.append(matched_key)

    # 3. Apply WPS Compatibility Sanitizer
    if sanitize_wps:
        sanitize_for_wps(
            doc,
            dynamic_row_indices=dynamic_rows,
            keep_together_row_indices=keep_together_rows,
            enforce_cover_break=True,
        )

    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))

    return {
        "output_path": str(dst),
        "filled_cover_fields": filled_cover_fields,
        "filled_sections": filled_sections,
        "images_inserted": images_inserted,
        "sanitized": bool(sanitize_wps),
    }
