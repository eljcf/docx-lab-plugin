"""Low-level OOXML helpers shared by the inspector, editor, builder and form filler.

Everything here is written so that the produced XML stays valid against the
ECMA-376 schema (child element order matters to Microsoft Word) and renders the
same way in WPS Office. Nothing in this module rewrites content the caller did
not touch.
"""

from __future__ import annotations

import copy
import os
import re
import tempfile
import zipfile
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import Any

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# --------------------------------------------------------------------------------------
# ECMA-376 child element orders (only the containers this package writes into)
# --------------------------------------------------------------------------------------

TBL_PR_ORDER: tuple[str, ...] = (
    "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual", "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize", "w:tblW", "w:jc", "w:tblCellSpacing", "w:tblInd",
    "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
    "w:tblCaption", "w:tblDescription", "w:tblPrChange",
)

TC_PR_ORDER: tuple[str, ...] = (
    "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd",
    "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark",
    "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange",
)

TR_PR_ORDER: tuple[str, ...] = (
    "w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter", "w:wBefore", "w:wAfter",
    "w:cantSplit", "w:trHeight", "w:tblHeader", "w:tblCellSpacing", "w:jc", "w:hidden",
    "w:ins", "w:del", "w:trPrChange",
)

P_PR_ORDER: tuple[str, ...] = (
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs",
    "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
    "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
    "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
    "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
    "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
    "w:pPrChange",
)

R_PR_ORDER: tuple[str, ...] = (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
    "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
    "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
    "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
    "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
    "w:eastAsianLayout", "w:specVanish", "w:oMath", "w:rPrChange",
)

SECT_PR_ORDER: tuple[str, ...] = (
    "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr", "w:type",
    "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType",
    "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection",
    "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange",
)

# CT_Compat: legacy boolean flags come first (ulTrailSpace among them), compatSetting last.
COMPAT_ORDER: tuple[str, ...] = (
    "w:useSingleBorderforContiguousCells", "w:wpJustification", "w:noTabHangInd",
    "w:noLeading", "w:spaceForUL", "w:noColumnBalance", "w:balanceSingleByteDoubleByteWidth",
    "w:noExtraLineSpacing", "w:doNotLeaveBackslashAlone", "w:ulTrailSpace",
    "w:doNotExpandShiftReturn", "w:spacingInWholePoints", "w:lineWrapLikeWord6",
    "w:printBodyTextBeforeHeader", "w:printColBlack", "w:wpSpaceWidth",
    "w:showBreaksInFrames", "w:subFontBySize", "w:suppressBottomSpacing",
    "w:suppressTopSpacing", "w:suppressSpacingAtTopOfPage", "w:suppressTopSpacingWP",
    "w:suppressSpBfAfterPgBrk", "w:swapBordersFacingPages", "w:convMailMergeEsc",
    "w:truncateFontHeightsLikeWP6", "w:mwSmallCaps", "w:usePrinterMetrics",
    "w:doNotSuppressParagraphBorders", "w:wrapTrailSpaces", "w:footnoteLayoutLikeWW8",
    "w:shapeLayoutLikeWW8", "w:alignTablesRowByRow", "w:forgetLastTabAlignment",
    "w:adjustLineHeightInTable", "w:autoSpaceLikeWord95", "w:noSpaceRaiseLower",
    "w:doNotUseHTMLParagraphAutoSpacing", "w:layoutRawTableWidth",
    "w:layoutTableRowsApart", "w:useWord97LineBreakRules", "w:doNotBreakWrappedTables",
    "w:doNotSnapToGridInCell", "w:selectFldWithFirstOrLastChar", "w:applyBreakingRules",
    "w:doNotWrapTextWithPunct", "w:doNotUseEastAsianBreakRules", "w:useWord2002TableStyleRules",
    "w:growAutofit", "w:useFELayout", "w:useNormalStyleForList",
    "w:doNotUseIndentAsNumberingTabStop", "w:useAltKinsokuLineBreakRules",
    "w:allowSpaceOfSameStyleInTable", "w:doNotSuppressIndentation", "w:doNotAutofitConstrainedTables",
    "w:autofitToFirstFixedWidthCell", "w:underlineTabInNumList", "w:displayHangulFixedWidth",
    "w:splitPgBreakAndParaMark", "w:doNotVertAlignCellWithSp", "w:doNotBreakConstrainedForcedTable",
    "w:doNotVertAlignInTxbx", "w:useAnsiKerningPairs", "w:cachedColBalance", "w:compatSetting",
)

SETTINGS_ORDER: tuple[str, ...] = (
    "w:writeProtection", "w:view", "w:zoom", "w:removePersonalInformation",
    "w:removeDateAndTime", "w:doNotDisplayPageBoundaries", "w:displayBackgroundShape",
    "w:printPostScriptOverText", "w:printFractionalCharacterWidth", "w:printFormsData",
    "w:embedTrueTypeFonts", "w:embedSystemFonts", "w:saveSubsetFonts", "w:saveFormsData",
    "w:mirrorMargins", "w:alignBordersAndEdges", "w:bordersDoNotSurroundHeader",
    "w:bordersDoNotSurroundFooter", "w:gutterAtTop", "w:hideSpellingErrors",
    "w:hideGrammaticalErrors", "w:activeWritingStyle", "w:proofState", "w:formsDesign",
    "w:attachedTemplate", "w:linkStyles", "w:stylePaneFormatFilter",
    "w:stylePaneSortMethod", "w:documentType", "w:mailMerge", "w:revisionView",
    "w:trackRevisions", "w:doNotTrackMoves", "w:doNotTrackFormatting",
    "w:documentProtection", "w:autoFormatOverride", "w:styleLockTheme",
    "w:styleLockQFSet", "w:defaultTabStop", "w:autoHyphenation",
    "w:consecutiveHyphenLimit", "w:hyphenationZone", "w:doNotHyphenateCaps",
    "w:showEnvelope", "w:summaryLength", "w:clickAndTypeStyle", "w:defaultTableStyle",
    "w:evenAndOddHeaders", "w:bookFoldRevPrinting", "w:bookFoldPrinting",
    "w:bookFoldPrintingSheets", "w:drawingGridHorizontalSpacing",
    "w:drawingGridVerticalSpacing", "w:displayHorizontalDrawingGridEvery",
    "w:displayVerticalDrawingGridEvery", "w:doNotUseMarginsForDrawingGridOrigin",
    "w:drawingGridHorizontalOrigin", "w:drawingGridVerticalOrigin",
    "w:doNotShadeFormData", "w:noPunctuationKerning", "w:characterSpacingControl",
    "w:printTwoOnOne", "w:strictFirstAndLastChars", "w:noLineBreaksAfter",
    "w:noLineBreaksBefore", "w:savePreviewPicture", "w:doNotValidateAgainstSchema",
    "w:saveInvalidXml", "w:ignoreMixedContent", "w:alwaysShowPlaceholderText",
    "w:doNotDemarcateInvalidXml", "w:saveXmlDataOnly", "w:useXSLTWhenSaving",
    "w:saveThroughXslt", "w:showXMLTags", "w:alwaysMergeEmptyNamespace",
    "w:updateFields", "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat",
    "w:docVars", "w:rsids", "m:mathPr", "w:attachedSchema", "w:themeFontLang",
    "w:clrSchemeMapping", "w:doNotIncludeSubdocsInStats", "w:doNotAutoCompressPictures",
    "w:forceUpgrade", "w:captions", "w:readModeInkLockDown", "w:smartTagType",
    "sl:schemaLibrary", "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol",
    "w:listSeparator",
)

_ORDER_CACHE: dict[tuple[str, ...], dict[str, int]] = {}

W_P = qn("w:p")
W_R = qn("w:r")
W_T = qn("w:t")
W_TBL = qn("w:tbl")
W_TR = qn("w:tr")
W_TC = qn("w:tc")
W_PPR = qn("w:pPr")
W_RPR = qn("w:rPr")
W_SECTPR = qn("w:sectPr")
W_BODY = qn("w:body")
W_DRAWING = qn("w:drawing")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

EMU_PER_DXA = 635
EMU_PER_CM = 360000


def _order_index(schema_order: tuple[str, ...]) -> dict[str, int]:
    idx = _ORDER_CACHE.get(schema_order)
    if idx is None:
        idx = {}
        for pos, tag in enumerate(schema_order):
            try:
                idx.setdefault(qn(tag), pos)
            except KeyError:  # unknown prefix (e.g. "sl:"), skip
                continue
        _ORDER_CACHE[schema_order] = idx
    return idx


def insert_in_schema_order(parent: Any, element: Any, schema_order: tuple[str, ...]) -> Any:
    """Insert ``element`` into ``parent`` before the first sibling that must follow it."""
    order = _order_index(schema_order)
    pos = order.get(element.tag)
    if pos is None:
        parent.append(element)
        return element
    for child in parent:
        child_pos = order.get(child.tag)
        if child_pos is not None and child_pos > pos:
            child.addprevious(element)
            return element
    parent.append(element)
    return element


def get_or_add_child(parent: Any, tag: str, schema_order: tuple[str, ...]) -> Any:
    """Return the first ``tag`` child of ``parent``; create it in schema order if missing."""
    el = parent.find(qn(tag))
    if el is None:
        el = insert_in_schema_order(parent, OxmlElement(tag), schema_order)
    return el


def remove_children(parent: Any, *tags: str) -> None:
    for tag in tags:
        for el in parent.findall(qn(tag)):
            parent.remove(el)


def reorder_children(parent: Any, schema_order: tuple[str, ...]) -> None:
    """Stable-sort known children of ``parent`` into schema order (repairs pre-existing disorder)."""
    order = _order_index(schema_order)
    children = list(parent)
    ranked = sorted(children, key=lambda c: order.get(c.tag, len(order)))
    if ranked != children:
        for child in children:
            parent.remove(child)
        parent.extend(ranked)


# --------------------------------------------------------------------------------------
# Text hygiene
# --------------------------------------------------------------------------------------

# XML 1.0 forbids most C0 controls, lone surrogates and U+FFFE/U+FFFF; lxml raises on them.
_ILLEGAL_XML_RE = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def clean_text(value: Any) -> str:
    """Coerce ``value`` to ``str`` and strip characters that are illegal in XML."""
    if value is None:
        return ""
    text = value if isinstance(value, str) else str(value)
    return _ILLEGAL_XML_RE.sub("", text)


def is_red_color_hex(hex_str: str | None) -> bool:
    """Return True for reddish ``RRGGBB`` values typically used for template hints."""
    if not hex_str:
        return False
    cleaned = hex_str.strip().lstrip("#").upper()
    if len(cleaned) != 6:
        return False
    try:
        r, g, b = int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)
    except ValueError:
        return False
    return r >= 180 and g <= 70 and b <= 70


def run_is_red(r_el: Any) -> bool:
    col = r_el.find(f"{W_RPR}/{qn('w:color')}")
    return col is not None and is_red_color_hex(col.get(qn("w:val")))


def paragraph_text(p_el: Any) -> str:
    """Visible text of a ``w:p`` (``w:t`` only, deleted text excluded)."""
    return "".join(t.text or "" for t in p_el.iter(W_T))


# --------------------------------------------------------------------------------------
# Fonts
# --------------------------------------------------------------------------------------

_THEME_FONT_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")


def set_rfonts(
    r_pr: Any,
    *,
    latin: str | None = None,
    east_asia: str | None = None,
    clear_theme: bool = True,
) -> None:
    """Write explicit fonts on ``r_pr`` (``w:rPr``). Theme attributes would override them."""
    r_fonts = get_or_add_child(r_pr, "w:rFonts", R_PR_ORDER)
    if clear_theme:
        for attr in _THEME_FONT_ATTRS:
            key = qn(attr)
            if key in r_fonts.attrib:
                del r_fonts.attrib[key]
    if latin:
        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
            r_fonts.set(qn(attr), latin)
    if east_asia:
        r_fonts.set(qn("w:eastAsia"), east_asia)


def copy_missing_fonts(dst_r: Any, src_r: Any) -> None:
    """Give ``dst_r`` the explicit fonts of ``src_r`` when ``dst_r`` has none of its own."""
    src_fonts = src_r.find(f"{W_RPR}/{qn('w:rFonts')}")
    if src_fonts is None:
        return
    dst_rpr = dst_r.find(W_RPR)
    if dst_rpr is None:
        dst_rpr = OxmlElement("w:rPr")
        dst_r.insert(0, dst_rpr)
    dst_fonts = dst_rpr.find(qn("w:rFonts"))
    if dst_fonts is None:
        insert_in_schema_order(dst_rpr, copy.deepcopy(src_fonts), R_PR_ORDER)
        return
    for key, val in src_fonts.attrib.items():
        if dst_fonts.get(key) is None:
            dst_fonts.set(key, val)


# --------------------------------------------------------------------------------------
# Geometry
# --------------------------------------------------------------------------------------


def _int(value: Any) -> int | None:
    try:
        return int(value) if value is not None else None
    except (TypeError, ValueError):
        return None


def governing_sectpr(el: Any) -> Any | None:
    """Return the ``w:sectPr`` that governs the section containing ``el``."""
    node = el
    while node is not None and node.getparent() is not None and node.getparent().tag != W_BODY:
        node = node.getparent()
    if node is None or node.getparent() is None:
        return None
    sib = node
    while sib is not None:
        if sib.tag == W_P:
            sp = sib.find(f"{W_PPR}/{W_SECTPR}")
            if sp is not None:
                return sp
        elif sib.tag == W_SECTPR:
            return sib
        sib = sib.getnext()
    return node.getparent().find(W_SECTPR)


def page_box_dxa(sect_pr: Any | None) -> tuple[int, int]:
    """Usable ``(width, height)`` of a section in twips (A4 / 3.17 cm margins by default)."""
    pg_w, pg_h = 11906, 16838
    left = right = 1800
    top = bottom = 1440
    if sect_pr is not None:
        pg_sz = sect_pr.find(qn("w:pgSz"))
        if pg_sz is not None:
            pg_w = _int(pg_sz.get(qn("w:w"))) or pg_w
            pg_h = _int(pg_sz.get(qn("w:h"))) or pg_h
        pg_mar = sect_pr.find(qn("w:pgMar"))
        if pg_mar is not None:
            vals = {k: _int(pg_mar.get(qn(f"w:{k}"))) for k in ("left", "right", "top", "bottom")}
            left = vals["left"] if vals["left"] is not None else left
            right = vals["right"] if vals["right"] is not None else right
            top = abs(vals["top"]) if vals["top"] is not None else top
            bottom = abs(vals["bottom"]) if vals["bottom"] is not None else bottom
    return max(1440, pg_w - left - right), max(1440, pg_h - top - bottom)


def _grid_widths(tbl_el: Any) -> list[int]:
    grid = tbl_el.find(qn("w:tblGrid"))
    if grid is None:
        return []
    out = []
    for gc in grid.findall(qn("w:gridCol")):
        w = _int(gc.get(qn("w:w")))
        out.append(w if w and w > 0 else 0)
    return out


def _row_spans(tr: Any) -> tuple[int, list[tuple[Any, int]]]:
    start = 0
    tr_pr = tr.find(qn("w:trPr"))
    if tr_pr is not None:
        gb = tr_pr.find(qn("w:gridBefore"))
        if gb is not None:
            start = max(0, _int(gb.get(qn("w:val"))) or 0)
    spans = []
    for tc in tr.findall(W_TC):
        span = 1
        gs = tc.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
        if gs is not None:
            span = max(1, _int(gs.get(qn("w:val"))) or 1)
        spans.append((tc, span))
    return start, spans


def tc_usable_width_emu(tc_el: Any) -> int:
    """Inner width (cell width minus horizontal margins) of a ``w:tc`` in EMU."""
    tr = tc_el.getparent()
    tbl = tr.getparent() if tr is not None else None
    grid = _grid_widths(tbl) if tbl is not None else []
    tbl_pr = tbl.find(qn("w:tblPr")) if tbl is not None else None

    width: int | None = None
    if grid and tr is not None:
        start, spans = _row_spans(tr)
        pos = start
        for tc, span in spans:
            if tc is tc_el:
                if pos + span <= len(grid):
                    width = sum(grid[pos : pos + span])
                break
            pos += span
    tc_w = tc_el.find(f"{qn('w:tcPr')}/{qn('w:tcW')}")
    if tc_w is not None and tc_w.get(qn("w:type")) in (None, "dxa"):
        w = _int(tc_w.get(qn("w:w")))
        if w and w > 0:
            width = min(width, w) if width else w
    if not width:
        width = page_box_dxa(governing_sectpr(tc_el))[0]

    left = right = 108
    for container, tag in ((tbl_pr, "w:tblCellMar"), (tc_el.find(qn("w:tcPr")), "w:tcMar")):
        mar = container.find(qn(tag)) if container is not None else None
        if mar is None:
            continue
        for side in ("w:left", "w:start"):
            el = mar.find(qn(side))
            if el is not None and _int(el.get(qn("w:w"))) is not None:
                left = _int(el.get(qn("w:w"))) or 0
                break
        for side in ("w:right", "w:end"):
            el = mar.find(qn(side))
            if el is not None and _int(el.get(qn("w:w"))) is not None:
                right = _int(el.get(qn("w:w"))) or 0
                break
    return max(567, width - left - right) * EMU_PER_DXA


def container_box_emu(anchor_el: Any) -> tuple[int, int]:
    """Usable ``(width, height)`` in EMU for content placed next to ``anchor_el``."""
    page_w, page_h = page_box_dxa(governing_sectpr(anchor_el))
    tc = anchor_el if anchor_el.tag == W_TC else None
    if tc is None:
        for ancestor in anchor_el.iterancestors(W_TC):
            tc = ancestor
            break
    width = tc_usable_width_emu(tc) if tc is not None else page_w * EMU_PER_DXA
    return width, page_h * EMU_PER_DXA


# --------------------------------------------------------------------------------------
# Tables
# --------------------------------------------------------------------------------------


def relax_row_height(tr: Any) -> bool:
    """Turn ``hRule="exact"`` into ``atLeast`` so inserted content is never clipped."""
    tr_h = tr.find(f"{qn('w:trPr')}/{qn('w:trHeight')}")
    if tr_h is not None and tr_h.get(qn("w:hRule")) == "exact":
        tr_h.set(qn("w:hRule"), "atLeast")
        return True
    return False


def lock_table_layout(tbl_el: Any) -> None:
    """Fix the layout of a table whose content changed so WPS keeps the grid widths.

    Only applied when the table has a complete ``tblGrid``; ``tcW`` values are synced to
    the grid for rows whose spans add up exactly (merged/irregular rows are left alone).
    """
    grid = _grid_widths(tbl_el)
    if not grid or any(w <= 0 for w in grid):
        return
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl_el.insert(0, tbl_pr)
    layout = get_or_add_child(tbl_pr, "w:tblLayout", TBL_PR_ORDER)
    layout.set(qn("w:type"), "fixed")
    reorder_children(tbl_pr, TBL_PR_ORDER)
    for tr in tbl_el.findall(W_TR):
        start, spans = _row_spans(tr)
        if start + sum(s for _, s in spans) != len(grid):
            continue
        pos = start
        for tc, span in spans:
            expected = sum(grid[pos : pos + span])
            pos += span
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                tc.insert(0, tc_pr)
            tc_w = get_or_add_child(tc_pr, "w:tcW", TC_PR_ORDER)
            if tc_w.get(qn("w:type")) in (None, "dxa", "auto"):
                tc_w.set(qn("w:w"), str(expected))
                tc_w.set(qn("w:type"), "dxa")


def ensure_cell_ends_with_paragraph(tc_el: Any) -> None:
    """Word requires the last block of a table cell to be a paragraph."""
    blocks = [c for c in tc_el if c.tag in (W_P, W_TBL)]
    if not blocks or blocks[-1].tag != W_P:
        tc_el.append(OxmlElement("w:p"))


# --------------------------------------------------------------------------------------
# Package-level fixes
# --------------------------------------------------------------------------------------


def iter_story_roots(doc: Any) -> Iterator[Any]:
    """Yield the body plus existing header/footer roots without creating new parts."""
    yield doc.element.body
    seen: set[int] = set()
    for rel in doc.part.rels.values():
        if rel.is_external or rel.reltype not in (RT.HEADER, RT.FOOTER):
            continue
        part = rel.target_part
        if id(part) in seen:
            continue
        seen.add(id(part))
        el = getattr(part, "element", None)
        if el is not None:
            yield el


def dedupe_drawing_ids(doc: Any) -> int:
    """Renumber only *duplicate* or invalid ``wp:docPr/@id`` values (Word rejects duplicates)."""
    seen: set[int] = set()
    dupes: list[Any] = []
    max_id = 0
    roots = list(iter_story_roots(doc))
    for root in roots:
        for node in root.iter(qn("wp:docPr")):
            val = _int(node.get("id"))
            if val is None or val <= 0 or val in seen:
                dupes.append(node)
            else:
                seen.add(val)
                max_id = max(max_id, val)
    for node in dupes:
        max_id += 1
        node.set("id", str(max_id))
    return len(dupes)


def ensure_ul_trail_space(doc: Any) -> None:
    """Make Word/WPS underline trailing spaces in cover blanks (``w:compat/w:ulTrailSpace``)."""
    settings = doc.settings.element
    compat = get_or_add_child(settings, "w:compat", SETTINGS_ORDER)
    if compat.find(qn("w:ulTrailSpace")) is None:
        insert_in_schema_order(compat, OxmlElement("w:ulTrailSpace"), COMPAT_ORDER)


# --------------------------------------------------------------------------------------
# Open / save
# --------------------------------------------------------------------------------------

_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def open_document(path: str | Path) -> Any:
    """Open a ``.docx`` with clear errors for unsupported inputs."""
    src = Path(path)
    if not src.is_file():
        raise FileNotFoundError(f"File not found: {src}")
    with src.open("rb") as fh:
        head = fh.read(8)
    if head == _OLE_MAGIC:
        raise ValueError(
            f"{src.name} is a legacy binary .doc/.wps file. Save it as .docx in Word or WPS first."
        )
    if not zipfile.is_zipfile(src):
        raise ValueError(f"{src.name} is not a valid .docx (not a ZIP package).")
    with zipfile.ZipFile(src) as zf:
        try:
            with zf.open("word/document.xml") as fh:
                prolog = fh.read(4096)
        except KeyError:
            raise ValueError(f"{src.name} has no word/document.xml; it is not a Word document.") from None
    if b"purl.oclc.org/ooxml/wordprocessingml" in prolog:
        raise ValueError(
            f"{src.name} is saved as 'Strict Open XML'. Re-save it as a standard Word Document (.docx)."
        )
    try:
        return Document(str(src))
    except ValueError as exc:
        raise ValueError(
            f"Cannot open {src.name}: {exc}. Only .docx documents are supported "
            "(save .docm/.dotx as .docx first)."
        ) from exc


def resolve_output(src: Path | None, output_path: str | Path, overwrite: bool) -> Path:
    dst = Path(output_path).expanduser()
    if dst.suffix.lower() != ".docx":
        raise ValueError(f"Output path must end with .docx: {dst}")
    if src is not None and not overwrite and dst.resolve() == src.resolve():
        raise ValueError(
            "output_path equals the input file. Pass overwrite=true to modify it in place."
        )
    return dst


def save_document(doc: Any, dst: Path) -> None:
    """Save atomically: write a temp file in the target directory, then replace."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{dst.stem}.", suffix=".docx", dir=dst.parent)
    os.close(fd)
    try:
        doc.save(tmp_name)
        os.replace(tmp_name, dst)
    except BaseException:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def iter_unique_tcs(tr: Any) -> Iterable[Any]:
    return tr.findall(W_TC)
