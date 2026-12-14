"""Create a new ``.docx`` from a JSON description (no template library).

Spec::

    {
      "page":   {"size": "A4|A3|A5|Letter|Legal", "orientation": "portrait|landscape",
                 "margins_cm": {"top": 2.54, "bottom": 2.54, "left": 3.18, "right": 3.18}},
      "font":   {"east_asia": "宋体", "latin": "Times New Roman", "size_pt": 12,
                 "line_spacing": 1.5, "first_line_indent": true, "justify": true},
      "heading_font": {"east_asia": "黑体", "latin": "Times New Roman"},
      "header": "页眉文字",
      "footer": "页脚文字",                       # optional, may contain {PAGE} / {NUMPAGES}
      "page_numbers": true | "第 {PAGE} 页 共 {NUMPAGES} 页",
      "properties": {"title": "...", "author": "...", "subject": "..."},
      "blocks": [ ... see blocks.py ... ]
    }
"""

from __future__ import annotations

import datetime as _dt
import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

from .blocks import BlockWriter, Cursor, ListFactory, StyleIndex
from .ooxml import (
    COMPAT_ORDER,
    P_PR_ORDER,
    R_PR_ORDER,
    SETTINGS_ORDER,
    clean_text,
    get_or_add_child,
    insert_in_schema_order,
    remove_children,
    resolve_output,
    save_document,
    set_rfonts,
)

PAGE_SIZES_CM = {
    "a4": (21.0, 29.7),
    "a3": (29.7, 42.0),
    "a5": (14.8, 21.0),
    "b5": (17.6, 25.0),
    "letter": (21.59, 27.94),
    "legal": (21.59, 35.56),
}
_HEADING_SIZES = {0: 22, 1: 16, 2: 15, 3: 14, 4: 12, 5: 12, 6: 12}
STYLE_ORDER = (
    "w:name", "w:aliases", "w:basedOn", "w:next", "w:link", "w:autoRedefine", "w:hidden",
    "w:uiPriority", "w:semiHidden", "w:unhideWhenUsed", "w:qFormat", "w:locked", "w:personal",
    "w:personalCompose", "w:personalReply", "w:rsid", "w:pPr", "w:rPr", "w:tblPr", "w:trPr",
    "w:tcPr", "w:tblStylePr",
)


def _set_size(r_pr: Any, size_pt: float) -> None:
    half = str(int(round(float(size_pt) * 2)))
    for tag in ("w:sz", "w:szCs"):
        get_or_add_child(r_pr, tag, R_PR_ORDER).set(qn("w:val"), half)


def _style_el(doc: Any, style_name: str) -> Any | None:
    try:
        return doc.styles[style_name].element
    except KeyError:
        return None


def _configure_styles(doc: Any, spec: dict) -> None:
    font = spec.get("font") or {}
    east = clean_text(font.get("east_asia", "宋体")) or "宋体"
    latin = clean_text(font.get("latin", "Times New Roman")) or "Times New Roman"
    size = float(font.get("size_pt", 12))
    line = float(font.get("line_spacing", 1.5))
    indent = font.get("first_line_indent", True)
    justify = font.get("justify", True)
    hfont = spec.get("heading_font") or {}
    h_east = clean_text(hfont.get("east_asia", "黑体")) or "黑体"
    h_latin = clean_text(hfont.get("latin", latin)) or latin

    styles_el = doc.styles.element
    defaults = get_or_add_child(styles_el, "w:docDefaults", ("w:docDefaults", "w:latentStyles", "w:style"))
    rpr_default = get_or_add_child(defaults, "w:rPrDefault", ("w:rPrDefault", "w:pPrDefault"))
    d_rpr = get_or_add_child(rpr_default, "w:rPr", ("w:rPr",))
    set_rfonts(d_rpr, latin=latin, east_asia=east)
    _set_size(d_rpr, size)
    lang = get_or_add_child(d_rpr, "w:lang", R_PR_ORDER)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")
    lang.set(qn("w:bidi"), "ar-SA")

    normal = _style_el(doc, "Normal")
    if normal is not None:
        n_ppr = get_or_add_child(normal, "w:pPr", STYLE_ORDER)
        sp = get_or_add_child(n_ppr, "w:spacing", P_PR_ORDER)
        sp.attrib.clear()
        sp.set(qn("w:before"), "0")
        sp.set(qn("w:after"), "0")
        sp.set(qn("w:line"), str(int(round(240 * line))))
        sp.set(qn("w:lineRule"), "auto")
        remove_children(n_ppr, "w:ind", "w:jc")
        if indent:
            ind = insert_in_schema_order(n_ppr, OxmlElement("w:ind"), P_PR_ORDER)
            ind.set(qn("w:firstLineChars"), "200")
            ind.set(qn("w:firstLine"), str(int(round(size * 20 * 2))))
        if justify:
            insert_in_schema_order(n_ppr, OxmlElement("w:jc"), P_PR_ORDER).set(qn("w:val"), "both")
        n_rpr = normal.find(qn("w:rPr"))
        if n_rpr is not None:
            remove_children(n_rpr, "w:rFonts", "w:sz", "w:szCs")

    for level in range(0, 7):
        name = "Title" if level == 0 else f"Heading {level}"
        st = _style_el(doc, name)
        if st is None:
            continue
        p_pr = get_or_add_child(st, "w:pPr", STYLE_ORDER)
        remove_children(p_pr, "w:pBdr", "w:shd", "w:ind", "w:spacing", "w:jc", "w:contextualSpacing")
        ind = insert_in_schema_order(p_pr, OxmlElement("w:ind"), P_PR_ORDER)
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")
        sp = insert_in_schema_order(p_pr, OxmlElement("w:spacing"), P_PR_ORDER)
        before, after = {0: (240, 240), 1: (240, 120), 2: (200, 100)}.get(level, (120, 60))
        sp.set(qn("w:before"), str(before))
        sp.set(qn("w:after"), str(after))
        sp.set(qn("w:line"), "240" if level == 0 else str(int(round(240 * min(line, 1.5)))))
        sp.set(qn("w:lineRule"), "auto")
        insert_in_schema_order(p_pr, OxmlElement("w:jc"), P_PR_ORDER).set(
            qn("w:val"), "center" if level == 0 else "left"
        )
        if p_pr.find(qn("w:keepNext")) is None:
            insert_in_schema_order(p_pr, OxmlElement("w:keepNext"), P_PR_ORDER)

        r_pr = get_or_add_child(st, "w:rPr", STYLE_ORDER)
        remove_children(r_pr, "w:color", "w:i", "w:iCs", "w:spacing", "w:kern", "w:caps")
        set_rfonts(r_pr, latin=h_latin, east_asia=h_east)
        get_or_add_child(r_pr, "w:b", R_PR_ORDER)
        get_or_add_child(r_pr, "w:bCs", R_PR_ORDER)
        get_or_add_child(r_pr, "w:color", R_PR_ORDER).set(qn("w:val"), "000000")
        _set_size(r_pr, _HEADING_SIZES.get(level, 12))


def _configure_page(doc: Any, spec: dict) -> None:
    page = spec.get("page") or {}
    w_cm, h_cm = PAGE_SIZES_CM.get(str(page.get("size", "A4")).lower(), PAGE_SIZES_CM["a4"])
    landscape = str(page.get("orientation", "portrait")).lower() == "landscape"
    margins = {"top": 2.54, "bottom": 2.54, "left": 3.18, "right": 3.18, **(page.get("margins_cm") or {})}
    for sec in doc.sections:
        sec.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
        sec.page_width = Cm(h_cm if landscape else w_cm)
        sec.page_height = Cm(w_cm if landscape else h_cm)
        sec.top_margin = Cm(float(margins["top"]))
        sec.bottom_margin = Cm(float(margins["bottom"]))
        sec.left_margin = Cm(float(margins["left"]))
        sec.right_margin = Cm(float(margins["right"]))
        sec.header_distance = Cm(1.5)
        sec.footer_distance = Cm(1.75)


def _field_runs(paragraph: Any, instr: str) -> None:
    p = paragraph._p
    for xml in (
        f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>',
        f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>',
        f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>',
        f'<w:r {nsdecls("w")}><w:t>1</w:t></w:r>',
        f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>',
    ):
        p.append(parse_xml(xml))


def _hf_paragraph(container: Any) -> Any:
    para = container.paragraphs[0] if container.paragraphs else container.add_paragraph()
    p_pr = para._p.get_or_add_pPr()
    ind = get_or_add_child(p_pr, "w:ind", P_PR_ORDER)
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return para


def _write_hf_text(para: Any, template: str) -> None:
    for piece in re.split(r"(\{PAGE\}|\{NUMPAGES\})", template):
        if piece == "{PAGE}":
            _field_runs(para, "PAGE")
        elif piece == "{NUMPAGES}":
            _field_runs(para, "NUMPAGES")
        elif piece:
            para.add_run(piece)
    for r in para._p.findall(qn("w:r")):
        r_pr = r.find(qn("w:rPr"))
        if r_pr is None:
            r_pr = OxmlElement("w:rPr")
            r.insert(0, r_pr)
        _set_size(r_pr, 9)


def _configure_header_footer(doc: Any, spec: dict) -> None:
    header = clean_text(spec.get("header", ""))
    footer = clean_text(spec.get("footer", ""))
    numbers = spec.get("page_numbers", False)
    sec = doc.sections[0]
    if header:
        _write_hf_text(_hf_paragraph(sec.header), header)
    if numbers and "{PAGE}" not in footer:
        tpl = numbers if isinstance(numbers, str) else "{PAGE}"
        footer = f"{footer}  {tpl}".strip() if footer else tpl
    if footer:
        _write_hf_text(_hf_paragraph(sec.footer), clean_text(footer))


def _modernize_settings(doc: Any) -> None:
    """Mark the file as Word 2013+ (mode 15) so Word does not open it in Compatibility Mode."""
    settings = doc.settings.element
    compat = get_or_add_child(settings, "w:compat", SETTINGS_ORDER)
    uri = "http://schemas.microsoft.com/office/word"
    for cs in compat.findall(qn("w:compatSetting")):
        if cs.get(qn("w:name")) == "compatibilityMode":
            cs.set(qn("w:val"), "15")
            return
    cs = OxmlElement("w:compatSetting")
    cs.set(qn("w:name"), "compatibilityMode")
    cs.set(qn("w:uri"), uri)
    cs.set(qn("w:val"), "15")
    insert_in_schema_order(compat, cs, COMPAT_ORDER)


def build_document(spec: dict[str, Any], base_dir: Path | None = None) -> tuple[Any, dict[str, Any]]:
    if not isinstance(spec, dict):
        raise ValueError("spec must be a JSON object")
    blocks = spec.get("blocks")
    if not isinstance(blocks, list) or not blocks:
        raise ValueError("spec.blocks must be a non-empty array")
    doc = Document()
    body = doc.element.body
    for child in list(body):  # the stock template may carry an empty paragraph
        if child.tag == qn("w:p") and not "".join(child.itertext()).strip():
            body.remove(child)
    _configure_page(doc, spec)
    _configure_styles(doc, spec)
    _modernize_settings(doc)
    _configure_header_footer(doc, spec)

    writer = BlockWriter(
        doc,
        Cursor(container=body),
        styles=StyleIndex(doc),
        lists=ListFactory(doc),
        base_dir=base_dir,
        code_east_asia=(spec.get("font") or {}).get("east_asia", "宋体"),
    )
    created = writer.write(blocks)

    props = spec.get("properties") or {}
    cp = doc.core_properties
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0, tzinfo=None)
    cp.title = clean_text(props.get("title", ""))
    cp.subject = clean_text(props.get("subject", ""))
    cp.author = clean_text(props.get("author", ""))
    cp.last_modified_by = clean_text(props.get("author", ""))
    cp.comments = ""
    cp.keywords = clean_text(props.get("keywords", ""))
    cp.created = now
    cp.modified = now
    cp.revision = 1
    return doc, {"blocks": len(blocks), "elements": len(created), "images": writer.images}


def create_docx(
    spec: dict[str, Any],
    output_path: str | Path,
    *,
    overwrite: bool = False,
    base_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Create a new document from ``spec`` and save it to ``output_path``."""
    dst = resolve_output(None, output_path, overwrite)
    if dst.exists() and not overwrite:
        raise ValueError(f"{dst} already exists. Pass overwrite=true to replace it.")
    doc, stats = build_document(spec, Path(base_dir) if base_dir else Path.cwd())
    save_document(doc, dst)
    return {"output_path": str(dst), **stats}


__all__ = ["build_document", "create_docx"]
