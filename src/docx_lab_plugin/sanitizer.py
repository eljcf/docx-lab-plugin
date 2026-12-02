"""OOXML & WPS Office compatibility sanitization utilities.

All lxml element presence checks strictly use ``is not None`` / ``is None``
to guarantee zero ``FutureWarning`` emissions across lxml versions.
"""

from __future__ import annotations

import copy
from collections.abc import Iterable, Mapping
from typing import Any

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

# Standard WordprocessingML namespaces
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

NS_MAP = {
    "w": W_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
    "r": R_NS,
}

# ECMA-376 strict child element orders
TBL_PR_ORDER: tuple[str, ...] = (
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
    "w:tblPrChange",
)

TC_PR_ORDER: tuple[str, ...] = (
    "w:cnfStyle",
    "w:tcW",
    "w:gridSpan",
    "w:hMerge",
    "w:vMerge",
    "w:tcBorders",
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
    "w:hideMark",
    "w:headers",
    "w:cellIns",
    "w:cellDel",
    "w:cellMerge",
    "w:tcPrChange",
)

TR_PR_ORDER: tuple[str, ...] = (
    "w:cnfStyle",
    "w:divId",
    "w:gridBefore",
    "w:gridAfter",
    "w:wBefore",
    "w:wAfter",
    "w:cantSplit",
    "w:trHeight",
    "w:tblHeader",
    "w:tblCellSpacing",
    "w:jc",
    "w:hidden",
    "w:ins",
    "w:del",
    "w:trPrChange",
)

P_PR_ORDER: tuple[str, ...] = (
    "w:pStyle",
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:framePr",
    "w:widowControl",
    "w:numPr",
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
)

R_PR_ORDER: tuple[str, ...] = (
    "w:rStyle",
    "w:rFonts",
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:caps",
    "w:smallCaps",
    "w:strike",
    "w:dstrike",
    "w:outline",
    "w:shadow",
    "w:emboss",
    "w:imprint",
    "w:noProof",
    "w:snapToGrid",
    "w:vanish",
    "w:webHidden",
    "w:color",
    "w:spacing",
    "w:w",
    "w:kern",
    "w:position",
    "w:sz",
    "w:szCs",
    "w:highlight",
    "w:u",
    "w:effect",
    "w:bdr",
    "w:shd",
    "w:fitText",
    "w:vertAlign",
    "w:rtl",
    "w:cs",
    "w:em",
    "w:lang",
    "w:eastAsianLayout",
    "w:specVanish",
    "w:oMath",
    "w:rPrChange",
)

SECT_PR_ORDER: tuple[str, ...] = (
    "w:headerReference",
    "w:footerReference",
    "w:footnotePr",
    "w:endnotePr",
    "w:type",
    "w:pgSz",
    "w:pgMar",
    "w:paperSrc",
    "w:pgBorders",
    "w:lnNumType",
    "w:pgNumType",
    "w:cols",
    "w:formProt",
    "w:vAlign",
    "w:noEndnote",
    "w:titlePg",
    "w:textDirection",
    "w:bidi",
    "w:rtlGutter",
    "w:docGrid",
    "w:printerSettings",
    "w:sectPrChange",
)

SETTINGS_ORDER: tuple[str, ...] = (
    "w:writeProtection",
    "w:view",
    "w:zoom",
    "w:removePersonalInformation",
    "w:removeDateAndTime",
    "w:doNotDisplayPageBoundaries",
    "w:displayBackgroundShape",
    "w:printPostScriptOverText",
    "w:printFractionalCharacterWidth",
    "w:printFormsData",
    "w:embedTrueTypeFonts",
    "w:embedSystemFonts",
    "w:saveSubsetFonts",
    "w:saveFormsData",
    "w:mirrorMargins",
    "w:alignBordersAndEdges",
    "w:bordersDoNotSurroundHeader",
    "w:bordersDoNotSurroundFooter",
    "w:gutterAtTop",
    "w:hideSpellingErrors",
    "w:hideGrammaticalErrors",
    "w:activeWritingStyle",
    "w:proofState",
    "w:formsDesign",
    "w:attachedTemplate",
    "w:linkStyles",
    "w:stylePaneFormatFilter",
    "w:stylePaneSortMethod",
    "w:documentType",
    "w:mailMerge",
    "w:revisionView",
    "w:trackRevisions",
    "w:doNotTrackMoves",
    "w:doNotTrackFormatting",
    "w:documentProtection",
    "w:autoFormatOverride",
    "w:styleLockTheme",
    "w:styleLockQFSet",
    "w:defaultTabStop",
    "w:autoHyphenation",
    "w:consecutiveHyphenLimit",
    "w:hyphenationZone",
    "w:doNotHyphenateCaps",
    "w:showEnvelope",
    "w:summaryLength",
    "w:clickAndTypeStyle",
    "w:defaultTableStyle",
    "w:evenAndOddHeaders",
    "w:bookFoldRevPrinting",
    "w:bookFoldPrinting",
    "w:bookFoldPrintingSheets",
    "w:drawingGridHorizontalSpacing",
    "w:drawingGridVerticalSpacing",
    "w:displayHorizontalDrawingGridEvery",
    "w:displayVerticalDrawingGridEvery",
    "w:doNotUseMarginsForDrawingGridOrigin",
    "w:drawingGridHorizontalOrigin",
    "w:drawingGridVerticalOrigin",
    "w:doNotShadeFormData",
    "w:noPunctuationKerning",
    "w:characterSpacingControl",
    "w:printTwoOnOne",
    "w:strictFirstAndLastChars",
    "w:noLineBreaksAfter",
    "w:noLineBreaksBefore",
    "w:savePreviewPicture",
    "w:doNotValidateAgainstSchema",
    "w:saveInvalidXml",
    "w:ignoreMixedContent",
    "w:alwaysShowPlaceholderText",
    "w:doNotDemarcateInvalidXml",
    "w:saveXmlDataOnly",
    "w:useXSLTWhenSaving",
    "w:saveThroughXslt",
    "w:showXMLTags",
    "w:alwaysMergeEmptyNamespace",
    "w:updateFields",
    "w:hdrShapeDefaults",
    "w:footnotePr",
    "w:endnotePr",
    "w:compat",
    "w:docVars",
    "w:rsids",
    "w:attachedSchema",
    "w:themeFontLang",
    "w:clrSchemeMapping",
    "w:doNotIncludeSubdocsInStats",
    "w:doNotAutoCompressPictures",
    "w:forceUpgrade",
    "w:captions",
    "w:readModeInkLockDown",
    "w:smartTagType",
    "w:shapeDefaults",
    "w:doNotEmbedSmartTags",
    "w:decimalSymbol",
    "w:listSeparator",
)

_CJK_FONT_HINTS: frozenset[str] = frozenset(
    {
        "宋体",
        "simsun",
        "黑体",
        "simhei",
        "楷体",
        "kaiti",
        "仿宋",
        "fangsong",
        "微软雅黑",
        "microsoft yahei",
        "等线",
        "dengxian",
        "华文中宋",
        "华文宋体",
        "华文楷体",
        "华文黑体",
        "思源宋体",
        "思源黑体",
    }
)

DEFAULT_KEEP_TOGETHER_KEYWORDS: tuple[str, ...] = (
    "指导教师批阅意见",
    "教师批阅意见",
    "教师评语",
    "备注",
)


def insert_in_schema_order(
    parent: Any,
    element: Any,
    schema_order: tuple[str, ...],
) -> None:
    """Insert ``element`` into ``parent`` honoring ECMA-376 child ordering."""
    qn_order = [qn(tag) for tag in schema_order]
    try:
        target_pos = qn_order.index(element.tag)
    except ValueError:
        parent.append(element)
        return

    later_tags = set(qn_order[target_pos + 1 :])
    for child in parent:
        if child.tag in later_tags:
            child.addprevious(element)
            return
    parent.append(element)


def is_red_color_hex(hex_str: str | None) -> bool:
    """Return True if a 6-hex-digit color string represents red instructional text."""
    if not hex_str:
        return False
    cleaned = hex_str.strip().lstrip("#").upper()
    if len(cleaned) != 6:
        return False
    try:
        r = int(cleaned[0:2], 16)
        g = int(cleaned[2:4], 16)
        b = int(cleaned[4:6], 16)
    except ValueError:
        return False
    return r >= 180 and g <= 70 and b <= 70


def ensure_run_fonts(
    r_el: Any,
    *,
    default_east_asia: str = "宋体",
    default_ascii: str = "Times New Roman",
) -> bool:
    """Ensure a ``<w:r>`` element has explicit ``w:eastAsia``, ``w:ascii``, and ``w:hAnsi``.

    Preserves any existing font names already configured on the run.
    Returns True if any attribute was added or modified.
    """
    rPr = r_el.find(qn("w:rPr"))
    modified = False
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_el.insert(0, rPr)
        modified = True

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        insert_in_schema_order(rPr, rFonts, R_PR_ORDER)
        modified = True

    ascii_val = rFonts.get(qn("w:ascii"))
    hansi_val = rFonts.get(qn("w:hAnsi"))
    ea_val = rFonts.get(qn("w:eastAsia"))

    if not ascii_val:
        ascii_val = hansi_val or default_ascii
        rFonts.set(qn("w:ascii"), ascii_val)
        modified = True

    if not hansi_val:
        rFonts.set(qn("w:hAnsi"), ascii_val)
        modified = True

    if not ea_val:
        if ascii_val and ascii_val.strip().lower() in _CJK_FONT_HINTS:
            ea_val = ascii_val
        else:
            ea_val = default_east_asia
        rFonts.set(qn("w:eastAsia"), ea_val)
        modified = True

    return modified


def set_run_fonts_wps_safe(
    run: Any,
    *,
    east_asia: str = "宋体",
    ascii_font: str = "Times New Roman",
    size_pt: float | None = None,
    bold: bool | None = None,
    color: RGBColor | None = None,
) -> None:
    """Explicitly set run typography including ``w:eastAsia``, ``w:ascii``, ``w:hAnsi``, ``w:cs``."""
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    run.font.name = ascii_font

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        insert_in_schema_order(rPr, rFonts, R_PR_ORDER)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), ascii_font)


def _safe_int(value: str | None) -> int | None:
    if value is None:
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def get_tc_usable_width_emu(
    tbl_el: Any,
    tc_el: Any,
    *,
    default_dxa: int = 8300,
) -> int:
    """Compute inner usable width of an lxml ``<w:tc>`` in EMU (``tcW - leftMar - rightMar``).

    Correctly handles ``gridSpan`` fallback via ``w:tblGrid/w:gridCol`` as well as
    percentage ``w:tcW`` values and cell-level ``w:tcMar`` overrides.
    """
    tbl_grid = tbl_el.find(qn("w:tblGrid"))
    grid_widths: list[int] = []
    if tbl_grid is not None:
        for gc in tbl_grid.findall(qn("w:gridCol")):
            w_val = _safe_int(gc.get(qn("w:w")))
            if w_val is not None and w_val > 0:
                grid_widths.append(w_val)

    tbl_pr = tbl_el.find(qn("w:tblPr"))
    tbl_total_dxa = sum(grid_widths) if grid_widths else None
    if tbl_total_dxa is None and tbl_pr is not None:
        tbl_w = tbl_pr.find(qn("w:tblW"))
        if tbl_w is not None and tbl_w.get(qn("w:type")) in (None, "dxa"):
            w_val = _safe_int(tbl_w.get(qn("w:w")))
            if w_val is not None and w_val > 0:
                tbl_total_dxa = w_val
    if tbl_total_dxa is None:
        tbl_total_dxa = default_dxa

    tc_pr = tc_el.find(qn("w:tcPr"))
    tc_w_dxa: int | None = None
    if tc_pr is not None:
        tc_w = tc_pr.find(qn("w:tcW"))
        if tc_w is not None:
            w_type = tc_w.get(qn("w:type"))
            w_val = _safe_int(tc_w.get(qn("w:w")))
            if w_val is not None and w_val > 0:
                if w_type in (None, "dxa"):
                    tc_w_dxa = w_val
                elif w_type == "pct":
                    tc_w_dxa = int(tbl_total_dxa * w_val / 5000)

    grid_span_w: int | None = None
    if grid_widths:
        # Locate this tc's grid column span inside its parent w:tr
        parent_tr = tc_el.getparent()
        if parent_tr is not None and parent_tr.tag == qn("w:tr"):
            col_cursor = 0
            tr_pr = parent_tr.find(qn("w:trPr"))
            if tr_pr is not None:
                gb = tr_pr.find(qn("w:gridBefore"))
                if gb is not None:
                    gb_val = _safe_int(gb.get(qn("w:val")))
                    if gb_val is not None and gb_val > 0:
                        col_cursor += gb_val
            tcs = parent_tr.findall(qn("w:tc"))
            row_spans: list[tuple[Any, int]] = []
            for sib in tcs:
                sib_pr = sib.find(qn("w:tcPr"))
                span = 1
                if sib_pr is not None:
                    gs = sib_pr.find(qn("w:gridSpan"))
                    if gs is not None:
                        gs_val = _safe_int(gs.get(qn("w:val")))
                        if gs_val is not None and gs_val > 0:
                            span = gs_val
                row_spans.append((sib, span))
            if col_cursor + sum(s for _, s in row_spans) == len(grid_widths):
                pos = col_cursor
                for sib, span in row_spans:
                    if sib is tc_el:
                        grid_span_w = sum(grid_widths[pos : pos + span])
                        break
                    pos += span

    if tc_w_dxa is not None and grid_span_w is not None:
        # Guard against stale tcW on merged cells before/after tblGrid sync
        tc_w_dxa = min(tc_w_dxa, grid_span_w)
    elif tc_w_dxa is None:
        if grid_span_w is not None:
            tc_w_dxa = grid_span_w
        elif grid_widths:
            tc_w_dxa = grid_widths[0]
        else:
            tc_w_dxa = tbl_total_dxa

    # Word default horizontal cell margin is 108 dxa (~0.19 cm) per side
    left_mar = 108
    right_mar = 108
    for container, mar_tag in ((tbl_pr, "w:tblCellMar"), (tc_pr, "w:tcMar")):
        if container is None:
            continue
        mar = container.find(qn(mar_tag))
        if mar is None:
            continue
        for side_tag in ("w:left", "w:start"):
            el = mar.find(qn(side_tag))
            if el is not None:
                w_val = _safe_int(el.get(qn("w:w")))
                if w_val is not None and w_val >= 0:
                    left_mar = w_val
                    break
        for side_tag in ("w:right", "w:end"):
            el = mar.find(qn(side_tag))
            if el is not None:
                w_val = _safe_int(el.get(qn("w:w")))
                if w_val is not None and w_val >= 0:
                    right_mar = w_val
                    break

    usable_dxa = max(1000, tc_w_dxa - left_mar - right_mar)
    return usable_dxa * 635


def get_cell_usable_width_emu(table: Any, cell: Any) -> int:
    """Compute inner usable width of a python-docx ``Cell`` in EMU."""
    return get_tc_usable_width_emu(table._tbl, cell._tc)


def has_hard_page_break_before_first_table(body_el: Any) -> tuple[bool, bool]:
    """Check whether a cover page before the first table has a hard page break.

    Returns ``(has_cover_before_table, has_hard_break)``.
    """
    children = list(body_el)
    first_tbl_idx = next(
        (i for i, el in enumerate(children) if el.tag == qn("w:tbl")),
        None,
    )
    if first_tbl_idx is None or first_tbl_idx == 0:
        return False, True

    # Find last non-empty element before first table
    last_content_idx: int | None = None
    for i in range(first_tbl_idx):
        el = children[i]
        if "".join(el.itertext()).strip():
            last_content_idx = i
        elif el.findall(f".//{qn('wp:inline')}") or el.findall(f".//{qn('wp:anchor')}"):
            last_content_idx = i

    if last_content_idx is None:
        return False, True

    # Check from last_content_idx (inclusive) up to first_tbl_idx (exclusive)
    for el in children[last_content_idx:first_tbl_idx]:
        for br in el.findall(f".//{qn('w:br')}"):
            if br.get(qn("w:type")) == "page":
                return True, True
        for p_pr in el.findall(f".//{qn('w:pPr')}"):
            if p_pr.find(qn("w:sectPr")) is not None:
                return True, True

    # Also check pageBreakBefore on first paragraph inside first table
    first_tbl_p = children[first_tbl_idx].find(f".//{qn('w:p')}")
    if first_tbl_p is not None:
        p_pr = first_tbl_p.find(qn("w:pPr"))
        if p_pr is not None:
            pbb = p_pr.find(qn("w:pageBreakBefore"))
            if pbb is not None:
                val = (pbb.get(qn("w:val")) or "true").lower()
                if val not in ("0", "false"):
                    return True, True

    return True, False


def _normalize_row_targets(
    raw_targets: Iterable[Any] | Mapping[int, Iterable[int]] | None,
) -> set[tuple[int, int]] | None:
    """Normalize row index inputs into ``set[(table_idx, row_idx)]`` or ``None``."""
    if raw_targets is None:
        return None
    normalized: set[tuple[int, int]] = set()
    if isinstance(raw_targets, Mapping):
        for t_idx, rows in raw_targets.items():
            for r_idx in rows:
                normalized.add((int(t_idx), int(r_idx)))
        return normalized
    for item in raw_targets:
        if isinstance(item, tuple) and len(item) == 2:
            normalized.add((int(item[0]), int(item[1])))
        else:
            normalized.add((0, int(item)))
    return normalized


def _is_non_empty_text_run(r_el: Any) -> bool:
    for t_el in r_el.findall(qn("w:t")):
        if t_el.text and t_el.text.strip():
            return True
    return False


def _iter_all_story_roots(doc: Any) -> list[Any]:
    """Return body plus existing header/footer XML roots without mutating OPC parts."""
    roots: list[Any] = [doc.element.body]
    seen_roots: set[Any] = {doc.element.body}
    header_footer_types = (RT.HEADER, RT.FOOTER)
    doc_part = getattr(doc, "part", None)
    rels = getattr(doc_part, "rels", None)
    if rels is not None:
        for rel in rels.values():
            if getattr(rel, "is_external", False):
                continue
            if rel.reltype not in header_footer_types:
                continue
            target_part = getattr(rel, "target_part", None)
            el = getattr(target_part, "element", None)
            if el is not None and el not in seen_roots:
                seen_roots.add(el)
                roots.append(el)
    return roots


def sanitize_for_wps(
    doc: Any,
    dynamic_row_indices: Iterable[Any] | Mapping[int, Iterable[int]] | None = None,
    keep_together_row_indices: Iterable[Any] | Mapping[int, Iterable[int]] | None = None,
    *,
    enforce_cover_break: bool = True,
) -> dict[str, Any]:
    """Apply full WPS Office & cross-renderer OOXML compatibility sanitization in-place.

    Args:
        doc: An open ``python-docx`` ``Document`` object.
        dynamic_row_indices: Optional row indices (``int`` for table 0, ``(table_idx, row_idx)``
            tuples, or ``{table_idx: [row_idx, ...]}``) whose ``hRule="exact"`` should be
            relaxed to ``"atLeast"`` and ``cantSplit`` removed. When ``None``, rows with
            ``hRule="exact"`` containing multi-paragraph/long text or drawings are auto-detected.
        keep_together_row_indices: Optional compact tail row indices to protect with
            ``w:cantSplit``. When ``None``, compact tail rows matching common signature/remark
            headings are auto-detected.
        enforce_cover_break: If True, inject a hard ``<w:br w:type="page"/>`` inside the last
            paragraph before the first table when a cover page exists without a hard break.

    Returns:
        JSON-serializable summary dictionary of applied sanitization actions.
    """
    summary: dict[str, Any] = {
        "ul_trail_space_added": False,
        "cover_break_added": False,
        "headings_keep_with_next": 0,
        "tables_fixed": 0,
        "exact_heights_relaxed": 0,
        "cant_split_removed": 0,
        "cant_split_added": 0,
        "drawing_ids_reassigned": 0,
        "runs_fonts_normalized": 0,
    }

    # 1. Inject w:compat/w:ulTrailSpace in settings.xml
    settings_el = doc.settings.element
    compat = settings_el.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        insert_in_schema_order(settings_el, compat, SETTINGS_ORDER)
    if compat.find(qn("w:ulTrailSpace")) is None:
        compat.append(OxmlElement("w:ulTrailSpace"))
        summary["ul_trail_space_added"] = True

    # 2. Isolate cover page from first table via a nextPage section break on the last cover
    #    paragraph (avoids WPS phantom blank Page 2 caused by trailing <w:br w:type="page"/>
    #    before a multi-page table while staying 100% compatible with Word, LibreOffice, and dxpdf).
    body_el = doc.element.body
    if enforce_cover_break and doc.tables:
        has_cover, has_break = has_hard_page_break_before_first_table(body_el)
        if has_cover and not has_break:
            body_children = list(body_el)
            first_tbl_idx = next(
                (i for i, el in enumerate(body_children) if el.tag == qn("w:tbl")),
                -1,
            )
            if first_tbl_idx > 0:
                prev_el = body_children[first_tbl_idx - 1]
                body_sect = body_el.find(qn("w:sectPr"))
                if body_sect is not None:
                    cover_sect = copy.deepcopy(body_sect)
                    for existing_type in list(cover_sect.findall(qn("w:type"))):
                        cover_sect.remove(existing_type)
                    type_el = OxmlElement("w:type")
                    type_el.set(qn("w:val"), "nextPage")
                    insert_in_schema_order(cover_sect, type_el, SECT_PR_ORDER)

                    # Keep titlePg (Different First Page) on the cover section only; remove it
                    # and first-page header/footer refs from Section 2 so Page 2 shows body headers/footers.
                    body_title_pg = body_sect.find(qn("w:titlePg"))
                    if body_title_pg is not None:
                        body_sect.remove(body_title_pg)
                        for ref_tag in ("w:headerReference", "w:footerReference"):
                            for ref in list(body_sect.findall(qn(ref_tag))):
                                if ref.get(qn("w:type")) == "first":
                                    body_sect.remove(ref)

                    # Do not restart page numbering on Section 2 if Section 1 already carries w:start
                    body_pg_num = body_sect.find(qn("w:pgNumType"))
                    if body_pg_num is not None and body_pg_num.get(qn("w:start")) is not None:
                        del body_pg_num.attrib[qn("w:start")]

                    if prev_el.tag == qn("w:p"):
                        target_p = prev_el
                    else:
                        target_p = OxmlElement("w:p")
                        body_children[first_tbl_idx].addprevious(target_p)

                    p_pr = target_p.find(qn("w:pPr"))
                    if p_pr is None:
                        p_pr = OxmlElement("w:pPr")
                        target_p.insert(0, p_pr)
                    existing_p_sect = p_pr.find(qn("w:sectPr"))
                    if existing_p_sect is not None:
                        p_pr.remove(existing_p_sect)
                    insert_in_schema_order(p_pr, cover_sect, P_PR_ORDER)
                else:
                    br_run = OxmlElement("w:r")
                    br_el = OxmlElement("w:br")
                    br_el.set(qn("w:type"), "page")
                    br_run.append(br_el)
                    if prev_el.tag == qn("w:p"):
                        prev_el.append(br_run)
                    else:
                        br_p = OxmlElement("w:p")
                        br_p.append(br_run)
                        body_children[first_tbl_idx].addprevious(br_p)
                summary["cover_break_added"] = True

    dyn_targets = _normalize_row_targets(dynamic_row_indices)
    kt_targets = _normalize_row_targets(keep_together_row_indices)

    # 3 & 4. Table layout locking, grid/tcW syncing, heading keep_with_next, row height & cantSplit
    for t_idx, tbl in enumerate(doc.tables):
        tbl_el = tbl._tbl
        tbl_pr = tbl_el.find(qn("w:tblPr"))
        if tbl_pr is None:
            tbl_pr = OxmlElement("w:tblPr")
            tbl_el.insert(0, tbl_pr)

        # Enforce w:tblLayout w:type="fixed" in strict CT_TblPr schema order
        existing_layout = tbl_pr.find(qn("w:tblLayout"))
        if existing_layout is not None:
            tbl_pr.remove(existing_layout)
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_layout.set(qn("w:type"), "fixed")
        insert_in_schema_order(tbl_pr, tbl_layout, TBL_PR_ORDER)
        summary["tables_fixed"] += 1

        # Sync tblW and per-tc tcW cleanly from tblGrid while respecting gridSpan / vMerge
        tbl_grid = tbl_el.find(qn("w:tblGrid"))
        grid_widths: list[int] = []
        if tbl_grid is not None:
            for gc in tbl_grid.findall(qn("w:gridCol")):
                w_val = _safe_int(gc.get(qn("w:w")))
                if w_val is not None and w_val > 0:
                    grid_widths.append(w_val)

        if grid_widths:
            total_w = sum(grid_widths)
            tbl_w = tbl_pr.find(qn("w:tblW"))
            if tbl_w is None:
                tbl_w = OxmlElement("w:tblW")
                insert_in_schema_order(tbl_pr, tbl_w, TBL_PR_ORDER)
            tbl_w.set(qn("w:w"), str(total_w))
            tbl_w.set(qn("w:type"), "dxa")

            for tr in tbl_el.findall(qn("w:tr")):
                col_cursor = 0
                tr_pr = tr.find(qn("w:trPr"))
                if tr_pr is not None:
                    gb = tr_pr.find(qn("w:gridBefore"))
                    if gb is not None:
                        gb_val = _safe_int(gb.get(qn("w:val")))
                        if gb_val is not None and gb_val > 0:
                            col_cursor += gb_val

                tcs = tr.findall(qn("w:tc"))
                row_spans: list[tuple[Any, int]] = []
                for tc in tcs:
                    tc_pr = tc.find(qn("w:tcPr"))
                    span = 1
                    if tc_pr is not None:
                        gs = tc_pr.find(qn("w:gridSpan"))
                        if gs is not None:
                            gs_val = _safe_int(gs.get(qn("w:val")))
                            if gs_val is not None and gs_val > 0:
                                span = gs_val
                    row_spans.append((tc, span))

                if col_cursor + sum(s for _, s in row_spans) == len(grid_widths):
                    pos = col_cursor
                    for tc, span in row_spans:
                        expected_w = sum(grid_widths[pos : pos + span])
                        pos += span
                        tc_pr = tc.find(qn("w:tcPr"))
                        if tc_pr is None:
                            tc_pr = OxmlElement("w:tcPr")
                            tc.insert(0, tc_pr)
                        tc_w = tc_pr.find(qn("w:tcW"))
                        if tc_w is None:
                            tc_w = OxmlElement("w:tcW")
                            insert_in_schema_order(tc_pr, tc_w, TC_PR_ORDER)
                        tc_w.set(qn("w:w"), str(expected_w))
                        tc_w.set(qn("w:type"), "dxa")

        # Keep section headings glued to their first body paragraph (dedup merged cells)
        seen_tcs: set[Any] = set()
        for r_idx, row in enumerate(tbl.rows):
            row_key = (t_idx, r_idx)
            row_text_parts: list[str] = []
            row_has_drawing = False
            row_has_red = False
            row_max_paras = 0
            row_first_heading = ""

            for cell in row.cells:
                tc_el = cell._tc
                if tc_el in seen_tcs:
                    continue
                seen_tcs.add(tc_el)
                paras = cell.paragraphs
                if len(paras) > row_max_paras:
                    row_max_paras = len(paras)
                if paras:
                    first_txt = paras[0].text.strip()
                    if not row_first_heading and first_txt:
                        row_first_heading = first_txt
                    if len(paras) >= 2 and first_txt:
                        paras[0].paragraph_format.keep_with_next = True
                        summary["headings_keep_with_next"] += 1
                row_text_parts.append(cell.text.strip())
                if tc_el.findall(f".//{qn('w:drawing')}"):
                    row_has_drawing = True
                if not row_has_red:
                    for col_el in tc_el.findall(f".//{qn('w:rPr')}/{qn('w:color')}"):
                        if is_red_color_hex(col_el.get(qn("w:val"))):
                            row_has_red = True
                            break

            # Determine explicit dynamic, auto-detected clipping exact height, and keep-together
            is_explicit_dynamic = dyn_targets is not None and row_key in dyn_targets
            tr_pr = row._tr.find(qn("w:trPr"))
            tr_h = tr_pr.find(qn("w:trHeight")) if tr_pr is not None else None
            total_chars = sum(len(t) for t in row_text_parts)
            is_clipping_exact = (
                tr_h is not None
                and tr_h.get(qn("w:hRule")) == "exact"
                and (row_has_drawing or row_max_paras >= 2 or total_chars > 60 or row_has_red)
            )

            is_keep_together = False
            if not is_explicit_dynamic:
                if kt_targets is not None:
                    is_keep_together = row_key in kt_targets
                elif row_first_heading and any(
                    kw in row_first_heading for kw in DEFAULT_KEEP_TOGETHER_KEYWORDS
                ):
                    is_keep_together = True

            if is_explicit_dynamic or is_clipping_exact:
                if tr_h is not None and tr_h.get(qn("w:hRule")) == "exact":
                    tr_h.set(qn("w:hRule"), "atLeast")
                    summary["exact_heights_relaxed"] += 1

            if is_explicit_dynamic or (is_clipping_exact and not is_keep_together):
                if tr_pr is not None:
                    cs = tr_pr.find(qn("w:cantSplit"))
                    if cs is not None:
                        tr_pr.remove(cs)
                        summary["cant_split_removed"] += 1
            elif is_keep_together:
                if tr_pr is None:
                    tr_pr = OxmlElement("w:trPr")
                    row._tr.insert(0, tr_pr)
                if tr_pr.find(qn("w:cantSplit")) is None:
                    insert_in_schema_order(tr_pr, OxmlElement("w:cantSplit"), TR_PR_ORDER)
                    summary["cant_split_added"] += 1

    # 5. Re-assign globally unique sequential IDs to all wp:docPr & pic:cNvPr nodes
    story_roots = _iter_all_story_roots(doc)
    next_id = 1
    for root in story_roots:
        for doc_pr in root.findall(f".//{qn('wp:docPr')}"):
            doc_pr.set("id", str(next_id))
            doc_pr.set("name", f"Picture {next_id}")
            next_id += 1
            summary["drawing_ids_reassigned"] += 1
    for root in story_roots:
        for c_nv_pr in root.findall(f".//{qn('pic:cNvPr')}"):
            c_nv_pr.set("id", str(next_id))
            next_id += 1
            summary["drawing_ids_reassigned"] += 1

    # 6. Ensure all non-empty text runs carry explicit w:eastAsia, w:ascii, w:hAnsi
    for root in story_roots:
        for r_el in root.findall(f".//{qn('w:r')}"):
            if _is_non_empty_text_run(r_el):
                if ensure_run_fonts(r_el):
                    summary["runs_fonts_normalized"] += 1

    return summary
