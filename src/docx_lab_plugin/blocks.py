"""Render JSON content blocks into OOXML at an arbitrary position of a document.

One renderer is shared by :mod:`builder` (new documents), :mod:`editor` (insertions into
existing documents) and :mod:`form` (lab-report style templates), so every code path
emits the same schema-valid, Word/WPS-neutral XML.

Supported block types::

    title | heading(level) | paragraph | subheading | bullet_list | numbered_list
    table | image | code | page_break

Text values accept ``**bold**`` inline markup; ``runs`` gives full per-run control.
"""

from __future__ import annotations

import copy
import random
import re
from collections.abc import Iterable
from pathlib import Path
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.image.image import Image
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.parts.numbering import NumberingPart
from docx.shared import Emu, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

from .ooxml import (
    EMU_PER_CM,
    EMU_PER_DXA,
    P_PR_ORDER,
    TC_PR_ORDER,
    TR_PR_ORDER,
    W_BODY,
    W_P,
    W_PPR,
    W_SECTPR,
    W_TC,
    clean_text,
    container_box_emu,
    ensure_cell_ends_with_paragraph,
    get_or_add_child,
    insert_in_schema_order,
    remove_children,
    set_rfonts,
)

BLOCK_TYPES = (
    "title", "heading", "paragraph", "subheading", "bullet_list", "numbered_list",
    "table", "image", "code", "page_break",
)

_ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_BOLD_RE = re.compile(r"\*\*(.+?)\*\*", re.S)

# Formatting that must not leak from a reference paragraph into new content.
_STRIP_PPR = ("w:pageBreakBefore", "w:keepNext", "w:sectPr", "w:numPr", "w:pPrChange",
              "w:framePr", "w:outlineLvl", "w:rPr")
_STRIP_RPR = ("w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:color", "w:highlight", "w:strike",
              "w:dstrike", "w:vanish", "w:webHidden", "w:shd", "w:rPrChange", "w:vertAlign",
              "w:caps", "w:smallCaps", "w:em")


def clean_ppr(p_pr: Any | None) -> Any | None:
    if p_pr is None:
        return None
    cloned = copy.deepcopy(p_pr)
    remove_children(cloned, *_STRIP_PPR)
    return cloned


def clean_rpr(r_pr: Any | None) -> Any | None:
    if r_pr is None:
        return None
    cloned = copy.deepcopy(r_pr)
    remove_children(cloned, *_STRIP_RPR)
    return cloned


def _zero_first_line(p_pr: Any) -> None:
    ind = get_or_add_child(p_pr, "w:ind", P_PR_ORDER)
    for attr in ("w:firstLine", "w:firstLineChars", "w:hanging", "w:hangingChars"):
        if qn(attr) in ind.attrib:
            del ind.attrib[qn(attr)]
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")


# --------------------------------------------------------------------------------------
# Style index (heading detection / lookup), built once per document
# --------------------------------------------------------------------------------------

_HEADING_NAME_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.I)


class StyleIndex:
    def __init__(self, doc: Any) -> None:
        self._names: dict[str, str] = {}
        self._levels: dict[str, int | None] = {}
        styles_el = doc.styles.element
        raw: dict[str, tuple[str, str | None, int | None]] = {}
        for st in styles_el.findall(qn("w:style")):
            if st.get(qn("w:type")) != "paragraph":
                continue
            sid = st.get(qn("w:styleId")) or ""
            name_el = st.find(qn("w:name"))
            name = (name_el.get(qn("w:val")) if name_el is not None else sid) or sid
            based = st.find(qn("w:basedOn"))
            olvl = st.find(f"{W_PPR}/{qn('w:outlineLvl')}")
            lvl = None
            if olvl is not None:
                try:
                    lvl = int(olvl.get(qn("w:val")))
                except (TypeError, ValueError):
                    lvl = None
            raw[sid] = (name, based.get(qn("w:val")) if based is not None else None, lvl)
            self._names[sid] = name
        self._by_name = {name.strip().lower(): sid for sid, name in self._names.items()}
        for sid in raw:
            self._levels[sid] = self._resolve_level(sid, raw, 0)

    def _resolve_level(self, sid: str, raw: dict, depth: int) -> int | None:
        if sid not in raw or depth > 10:
            return None
        name, based, olvl = raw[sid]
        lname = name.strip().lower()
        if lname == "title":
            return 0
        m = _HEADING_NAME_RE.match(lname)
        if m:
            return int(m.group(1))
        if olvl is not None:
            return olvl + 1 if 0 <= olvl <= 8 else None
        return self._resolve_level(based, raw, depth + 1) if based else None

    def style_name(self, p_el: Any) -> str:
        ps = p_el.find(f"{W_PPR}/{qn('w:pStyle')}")
        sid = ps.get(qn("w:val")) if ps is not None else None
        return self._names.get(sid, sid or "") if sid else "Normal"

    def heading_level(self, p_el: Any) -> int | None:
        """1-9 for headings, 0 for Title, None for body text."""
        p_pr = p_el.find(W_PPR)
        if p_pr is not None:
            olvl = p_pr.find(qn("w:outlineLvl"))
            if olvl is not None:
                try:
                    v = int(olvl.get(qn("w:val")))
                    return v + 1 if 0 <= v <= 8 else None
                except (TypeError, ValueError):
                    pass
            ps = p_pr.find(qn("w:pStyle"))
            if ps is not None:
                return self._levels.get(ps.get(qn("w:val")))
        return None

    def heading_style_id(self, level: int) -> str | None:
        if level == 0:
            return self._by_name.get("title")
        sid = self._by_name.get(f"heading {level}")
        if sid:
            return sid
        for cand, lvl in self._levels.items():
            if lvl == level:
                return cand
        return None

    def style_id_by_name(self, name: str) -> str | None:
        key = name.strip().lower()
        if key in self._by_name:
            return self._by_name[key]
        return name if name in self._names else None


# --------------------------------------------------------------------------------------
# Numbering (real Word lists, schema-ordered, works in WPS)
# --------------------------------------------------------------------------------------

_BULLETS = ("•", "◦", "▪")
_NUM_FORMATS = (("decimal", "%1."), ("lowerLetter", "%2)"), ("lowerRoman", "%3."))


class ListFactory:
    def __init__(self, doc: Any) -> None:
        self._doc = doc
        self._root: Any | None = None
        self._bullet_num: int | None = None
        self._abstract: dict[str, int] = {}

    def _numbering_root(self) -> Any:
        if self._root is not None:
            return self._root
        doc_part = self._doc.part
        for rel in doc_part.rels.values():
            if rel.reltype == RT.NUMBERING and not rel.is_external:
                self._root = rel.target_part.element
                return self._root
        partname = PackURI("/word/numbering.xml")
        existing = {str(p.partname) for p in doc_part.package.iter_parts()}
        n = 1
        while str(partname) in existing:
            n += 1
            partname = PackURI(f"/word/numbering{n}.xml")
        blob = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering {nsdecls("w")}/>'.encode()
        part = NumberingPart.load(partname, CT.WML_NUMBERING, blob, doc_part.package)
        doc_part.relate_to(part, RT.NUMBERING)
        self._root = part.element
        return self._root

    @staticmethod
    def _max_attr(root: Any, tag: str, attr: str) -> int:
        best = 0
        for el in root.findall(qn(tag)):
            try:
                best = max(best, int(el.get(qn(attr))))
            except (TypeError, ValueError):
                continue
        return best

    def _abstract_id(self, kind: str) -> int:
        if kind in self._abstract:
            return self._abstract[kind]
        root = self._numbering_root()
        aid = self._max_attr(root, "w:abstractNum", "w:abstractNumId") + 1
        levels = []
        for i in range(9):
            left = 420 * (i + 1)
            if kind == "bullet":
                fmt, text = "bullet", _BULLETS[i % 3]
            else:
                fmt, pattern = _NUM_FORMATS[i % 3]
                text = pattern.replace("%1", f"%{i + 1}").replace("%2", f"%{i + 1}").replace("%3", f"%{i + 1}")
            levels.append(
                f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{left}" w:hanging="420"/></w:pPr></w:lvl>'
            )
        xml = (
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{aid}">'
            f'<w:nsid w:val="{random.getrandbits(32):08X}"/>'
            f'<w:multiLevelType w:val="hybridMultilevel"/>{"".join(levels)}</w:abstractNum>'
        )
        el = parse_xml(xml)
        anchor = root.find(qn("w:num"))
        if anchor is None:
            anchor = root.find(qn("w:numIdMacAtCleanup"))
        if anchor is not None:
            anchor.addprevious(el)
        else:
            root.append(el)
        self._abstract[kind] = aid
        return aid

    def new_num(self, ordered: bool) -> int:
        """Return a ``numId``; numbered lists restart at 1, bullets share one definition."""
        if not ordered and self._bullet_num is not None:
            return self._bullet_num
        root = self._numbering_root()
        aid = self._abstract_id("number" if ordered else "bullet")
        num_id = self._max_attr(root, "w:num", "w:numId") + 1
        override = (
            '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' if ordered else ""
        )
        el = parse_xml(
            f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{aid}"/>{override}</w:num>'
        )
        tail = root.find(qn("w:numIdMacAtCleanup"))
        if tail is not None:
            tail.addprevious(el)
        else:
            root.append(el)
        if not ordered:
            self._bullet_num = num_id
        return num_id


# --------------------------------------------------------------------------------------
# Cursor
# --------------------------------------------------------------------------------------


class Cursor:
    """Where new block elements go: after/before an element, or appended to a container."""

    def __init__(self, *, after: Any = None, before: Any = None, container: Any = None) -> None:
        if sum(x is not None for x in (after, before, container)) != 1:
            raise ValueError("Cursor needs exactly one of after/before/container")
        self.after, self.before, self.container = after, before, container

    def place(self, el: Any) -> Any:
        if self.after is not None:
            self.after.addnext(el)
            self.after = el
        elif self.before is not None:
            self.before.addprevious(el)
        else:
            c = self.container
            tail = c.find(W_SECTPR) if c.tag == W_BODY else None
            if tail is not None:
                tail.addprevious(el)
            else:
                c.append(el)
        return el


# --------------------------------------------------------------------------------------
# Writer
# --------------------------------------------------------------------------------------


class BlockWriter:
    """Render blocks at ``cursor``.

    Args:
        doc: python-docx Document.
        cursor: insertion point.
        body_ppr / body_rpr: reference formatting cloned onto body paragraphs (edit mode).
            ``None`` means "inherit the paragraph style" (create mode).
        styles: shared :class:`StyleIndex`.
        lists: shared :class:`ListFactory`.
        base_dir: directory for resolving relative image paths.
    """

    def __init__(
        self,
        doc: Any,
        cursor: Cursor,
        *,
        body_ppr: Any | None = None,
        body_rpr: Any | None = None,
        styles: StyleIndex | None = None,
        lists: ListFactory | None = None,
        base_dir: Path | None = None,
        code_east_asia: str | None = None,
    ) -> None:
        self.doc = doc
        self.cursor = cursor
        self.body_ppr = clean_ppr(body_ppr)
        self.body_rpr = clean_rpr(body_rpr)
        self.styles = styles or StyleIndex(doc)
        self.lists = lists or ListFactory(doc)
        self.base_dir = base_dir
        self.code_east_asia = code_east_asia
        self._parent = doc._body
        self._pending_break = False
        self.created: list[Any] = []
        self.images = 0

    # ---- public -----------------------------------------------------------------------

    def write(self, blocks: Iterable[Any]) -> list[Any]:
        if isinstance(blocks, (str, dict)):
            blocks = [blocks]
        for idx, block in enumerate(blocks):
            if isinstance(block, str):
                block = {"type": "paragraph", "text": block}
            if not isinstance(block, dict):
                raise ValueError(f"Block #{idx} must be an object or string, got {type(block).__name__}")
            kind = str(block.get("type", "paragraph")).strip().lower()
            handler = getattr(self, f"_b_{kind}", None)
            if handler is None:
                raise ValueError(f"Unknown block type {kind!r}. Supported: {', '.join(BLOCK_TYPES)}")
            handler(block)
        if self._pending_break:
            self._emit_break_paragraph()
        seen: set[int] = set()
        for el in self.created:
            parent = el.getparent()
            if parent is not None and parent.tag == W_TC and id(parent) not in seen:
                seen.add(id(parent))
                ensure_cell_ends_with_paragraph(parent)
        return self.created

    # ---- primitives -------------------------------------------------------------------

    def _place(self, el: Any) -> Any:
        self.cursor.place(el)
        self.created.append(el)
        return el

    def _new_paragraph(self, p_pr: Any | None = None, *, allow_break: bool = True) -> Paragraph:
        p = OxmlElement("w:p")
        if p_pr is not None:
            p.append(copy.deepcopy(p_pr))
        self._place(p)
        para = Paragraph(p, self._parent)
        if self._pending_break and allow_break:
            para.paragraph_format.page_break_before = True
            self._pending_break = False
        return para

    def _emit_break_paragraph(self) -> None:
        self._pending_break = False
        p = OxmlElement("w:p")
        r = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r.append(br)
        p.append(r)
        self._place(p)

    def add_runs(self, para: Paragraph, content: Any, r_pr: Any | None, **base: Any) -> None:
        """Append text (``str`` with ``**bold**`` markup) or a ``runs`` list to ``para``."""
        segments: list[tuple[str, dict[str, Any]]] = []
        if isinstance(content, list):
            for item in content:
                if isinstance(item, dict):
                    segments.append((clean_text(item.get("text", "")), {**base, **item}))
                else:
                    segments.append((clean_text(item), dict(base)))
        else:
            text = clean_text(content)
            pos = 0
            for m in _BOLD_RE.finditer(text):
                if m.start() > pos:
                    segments.append((text[pos : m.start()], dict(base)))
                segments.append((m.group(1), {**base, "bold": True}))
                pos = m.end()
            if pos < len(text) or not segments:
                segments.append((text[pos:], dict(base)))
        for text, fmt in segments:
            if not text:
                continue
            run = para.add_run()
            if r_pr is not None:
                run._r.insert(0, copy.deepcopy(r_pr))
            run.text = text
            _apply_run_format(run, fmt)

    # ---- block handlers ---------------------------------------------------------------

    def _text_of(self, block: dict) -> Any:
        if "runs" in block and isinstance(block["runs"], list):
            return block["runs"]
        return block.get("text", "")

    def _b_paragraph(self, block: dict) -> None:
        p_pr = self.body_ppr
        style = block.get("style")
        para = self._new_paragraph(p_pr)
        if style:
            sid = self.styles.style_id_by_name(str(style))
            if sid:
                pstyle = get_or_add_child(para._p.get_or_add_pPr(), "w:pStyle", P_PR_ORDER)
                pstyle.set(qn("w:val"), sid)
        _apply_paragraph_format(para, block)
        self.add_runs(para, self._text_of(block), self.body_rpr)

    def _b_subheading(self, block: dict) -> None:
        para = self._new_paragraph(self.body_ppr)
        _zero_first_line(para._p.get_or_add_pPr())
        pf = para.paragraph_format
        pf.keep_with_next = True
        pf.space_before = Pt(6)
        pf.space_after = Pt(3)
        _apply_paragraph_format(para, block)
        self.add_runs(para, self._text_of(block), self.body_rpr, bold=True)

    def _b_title(self, block: dict) -> None:
        self._b_heading({**block, "level": 0})

    def _b_heading(self, block: dict) -> None:
        try:
            level = int(block.get("level", 1))
        except (TypeError, ValueError):
            level = 1
        level = min(max(level, 0), 9)
        sid = self.styles.heading_style_id(level)
        if sid:
            para = self._new_paragraph()
            pstyle = get_or_add_child(para._p.get_or_add_pPr(), "w:pStyle", P_PR_ORDER)
            pstyle.set(qn("w:val"), sid)
            _apply_paragraph_format(para, block)
            self.add_runs(para, self._text_of(block), None)
            return
        # No heading style in this document: emulate one from the body formatting.
        para = self._new_paragraph(self.body_ppr)
        p_pr = para._p.get_or_add_pPr()
        _zero_first_line(p_pr)
        if level > 0:
            olvl = get_or_add_child(p_pr, "w:outlineLvl", P_PR_ORDER)
            olvl.set(qn("w:val"), str(level - 1))
        pf = para.paragraph_format
        pf.keep_with_next = True
        pf.space_before = Pt(12 if level <= 1 else 6)
        pf.space_after = Pt(6 if level <= 1 else 3)
        if level == 0:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_paragraph_format(para, block)
        size = {0: 22, 1: 16, 2: 14, 3: 13}.get(level, 12)
        self.add_runs(para, self._text_of(block), self.body_rpr, bold=True, size_pt=size)

    def _b_bullet_list(self, block: dict) -> None:
        self._list(block, ordered=False)

    def _b_numbered_list(self, block: dict) -> None:
        self._list(block, ordered=True)

    def _list(self, block: dict, *, ordered: bool) -> None:
        items = block.get("items") or []
        if not isinstance(items, list):
            raise ValueError("List block 'items' must be an array")
        num_id = self.lists.new_num(ordered)
        base_ppr = clean_ppr(self.body_ppr)
        if base_ppr is not None:
            remove_children(base_ppr, "w:ind")
        lp_sid = self.styles.style_id_by_name("List Paragraph")

        def emit(entries: list, depth: int) -> None:
            for entry in entries:
                children = None
                content: Any = entry
                if isinstance(entry, dict):
                    children = entry.get("items")
                    content = entry.get("runs") if isinstance(entry.get("runs"), list) else entry.get("text", "")
                elif isinstance(entry, list):
                    emit(entry, depth + 1)
                    continue
                para = self._new_paragraph(base_ppr)
                p_pr = para._p.get_or_add_pPr()
                if lp_sid and p_pr.find(qn("w:pStyle")) is None:
                    get_or_add_child(p_pr, "w:pStyle", P_PR_ORDER).set(qn("w:val"), lp_sid)
                num_pr = parse_xml(
                    f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{min(depth, 8)}"/>'
                    f'<w:numId w:val="{num_id}"/></w:numPr>'
                )
                remove_children(p_pr, "w:numPr", "w:ind")
                insert_in_schema_order(p_pr, num_pr, P_PR_ORDER)
                # Direct indent beats a style-level firstLineChars (common in Chinese docs).
                insert_in_schema_order(
                    p_pr,
                    parse_xml(
                        f'<w:ind {nsdecls("w")} w:left="{420 * (min(depth, 8) + 1)}" '
                        'w:hanging="420" w:firstLineChars="0"/>'
                    ),
                    P_PR_ORDER,
                )
                self.add_runs(para, content, self.body_rpr)
                if isinstance(children, list) and children:
                    emit(children, depth + 1)

        emit(items, 0)

    def _b_code(self, block: dict) -> None:
        text = clean_text(block.get("text", "")).replace("\r\n", "\n").replace("\r", "\n")
        p_pr = parse_xml(
            f'<w:pPr {nsdecls("w")}>'
            '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="D0D7DE"/>'
            '<w:left w:val="single" w:sz="4" w:space="4" w:color="D0D7DE"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="D0D7DE"/>'
            '<w:right w:val="single" w:sz="4" w:space="4" w:color="D0D7DE"/></w:pBdr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="F6F8FA"/>'
            '<w:spacing w:before="80" w:after="120" w:line="240" w:lineRule="auto"/>'
            '<w:ind w:left="170" w:right="113" w:firstLine="0" w:firstLineChars="0"/>'
            '<w:jc w:val="left"/></w:pPr>'
        )
        para = self._new_paragraph(p_pr)
        r_pr = parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr>')
        set_rfonts(r_pr, latin="Consolas", east_asia=self.code_east_asia)
        run = para.add_run()
        run._r.insert(0, r_pr)
        run.text = text  # python-docx turns \n into <w:br/> and \t into <w:tab/>

    def _b_page_break(self, block: dict) -> None:
        if self._pending_break:
            self._emit_break_paragraph()
        self._pending_break = True

    def _b_image(self, block: dict) -> None:
        raw = block.get("path")
        if not raw:
            raise ValueError("Image block requires 'path'")
        img_path = resolve_image_path(str(raw), self.base_dir)
        try:
            info = Image.from_file(str(img_path))
        except Exception as exc:  # unsupported/corrupt image -> readable message
            raise ValueError(
                f"Unsupported or corrupt image {img_path.name}: {exc}. Use PNG, JPEG, GIF, BMP or TIFF."
            ) from exc

        p_pr = parse_xml(
            f'<w:pPr {nsdecls("w")}><w:spacing w:before="120" w:after="60"/>'
            '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
        )
        para = self._new_paragraph(p_pr)
        caption = clean_text(block.get("caption", ""))
        if caption:
            para.paragraph_format.keep_with_next = True
        box_w, box_h = container_box_emu(para._p)

        native_w = int(info.width) or box_w
        native_h = int(info.height) or box_w
        if block.get("width_cm"):
            target_w = int(float(block["width_cm"]) * EMU_PER_CM)
        else:
            ratio = float(block.get("max_width_ratio", 0.9))
            ratio = max(0.05, min(1.0, ratio))
            target_w = min(native_w, int(box_w * ratio))
        target_w = max(1, min(target_w, box_w))
        target_h = int(target_w * native_h / max(native_w, 1))
        max_h = int(box_h * 0.85)
        if target_h > max_h:
            target_w = int(target_w * max_h / target_h)
            target_h = max_h
        para.add_run().add_picture(str(img_path), width=Emu(target_w), height=Emu(target_h))
        self.images += 1

        if caption:
            cap_ppr = parse_xml(
                f'<w:pPr {nsdecls("w")}><w:spacing w:before="0" w:after="120"/>'
                '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr>'
            )
            cap = self._new_paragraph(cap_ppr, allow_break=False)
            self.add_runs(cap, caption, self.body_rpr, size_pt=block.get("caption_size_pt", 9))

    def _b_table(self, block: dict) -> None:
        rows = block.get("rows") or []
        if not isinstance(rows, list) or not rows or not all(isinstance(r, list) for r in rows):
            raise ValueError("Table block requires 'rows' as a non-empty array of arrays")
        n_cols = max(len(r) for r in rows) or 1
        header = bool(block.get("header", True))

        if self._pending_break:
            self._emit_break_paragraph()
        tbl = OxmlElement("w:tbl")
        self._place(tbl)
        box_w = container_box_emu(tbl)[0] // EMU_PER_DXA
        widths = _column_widths(block.get("col_widths_cm"), n_cols, box_w)
        total = sum(widths)
        align = str(block.get("align", "center")).lower()
        tbl.append(
            parse_xml(
                f'<w:tblPr {nsdecls("w")}><w:tblW w:w="{total}" w:type="dxa"/>'
                f'<w:jc w:val="{ {"left": "left", "right": "right"}.get(align, "center") }"/>'
                + (_borders_xml() if block.get("borders", True) else "")
                + '<w:tblLayout w:type="fixed"/>'
                '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
                '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" '
                'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
            )
        )
        tbl.append(
            parse_xml(
                f'<w:tblGrid {nsdecls("w")}>'
                + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
                + "</w:tblGrid>"
            )
        )
        cell_ppr = clean_ppr(self.body_ppr)
        if cell_ppr is None:
            cell_ppr = OxmlElement("w:pPr")
        _zero_first_line(cell_ppr)
        ind = cell_ppr.find(qn("w:ind"))
        for attr in ("w:left", "w:right", "w:leftChars", "w:rightChars", "w:start", "w:end"):
            if ind is not None and qn(attr) in ind.attrib:
                del ind.attrib[qn(attr)]
        spacing = get_or_add_child(cell_ppr, "w:spacing", P_PR_ORDER)
        spacing.attrib.clear()
        spacing.set(qn("w:before"), "40")
        spacing.set(qn("w:after"), "40")
        spacing.set(qn("w:line"), "264")
        spacing.set(qn("w:lineRule"), "auto")
        col_align = block.get("col_align") or []
        font_size = block.get("font_size_pt")

        for r_idx, row in enumerate(rows):
            tr = OxmlElement("w:tr")
            tbl.append(tr)
            is_header = header and r_idx == 0
            if is_header:
                tr_pr = OxmlElement("w:trPr")
                insert_in_schema_order(tr_pr, OxmlElement("w:tblHeader"), TR_PR_ORDER)
                tr.append(tr_pr)
            for c_idx in range(n_cols):
                value = row[c_idx] if c_idx < len(row) else ""
                tc = OxmlElement("w:tc")
                tr.append(tc)
                tc_pr = OxmlElement("w:tcPr")
                tc.append(tc_pr)
                tc_w = insert_in_schema_order(tc_pr, OxmlElement("w:tcW"), TC_PR_ORDER)
                tc_w.set(qn("w:w"), str(widths[c_idx]))
                tc_w.set(qn("w:type"), "dxa")
                if is_header:
                    insert_in_schema_order(
                        tc_pr,
                        parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F2F2F2"/>'),
                        TC_PR_ORDER,
                    )
                v_align = insert_in_schema_order(tc_pr, OxmlElement("w:vAlign"), TC_PR_ORDER)
                v_align.set(qn("w:val"), "center")

                cell_block = value if isinstance(value, dict) else {"text": "" if value is None else value}
                p = OxmlElement("w:p")
                p.append(copy.deepcopy(cell_ppr))
                tc.append(p)
                para = Paragraph(p, self._parent)
                a = cell_block.get("align") or (col_align[c_idx] if c_idx < len(col_align) else None)
                if is_header and not a:
                    a = "center"
                if a in _ALIGN:
                    para.alignment = _ALIGN[a]
                fmt: dict[str, Any] = {}
                if is_header:
                    fmt["bold"] = True
                if font_size:
                    fmt["size_pt"] = font_size
                self.add_runs(para, self._text_of(cell_block), self.body_rpr, **fmt)

        for merge in block.get("merge") or []:
            try:
                r1, c1, r2, c2 = (int(x) for x in merge)
                table = Table(tbl, self._parent)
                table.cell(r1, c1).merge(table.cell(r2, c2))
            except Exception as exc:
                raise ValueError(f"Invalid merge range {merge!r}: {exc}") from exc


# --------------------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------------------


def _borders_xml() -> str:
    sides = "".join(
        f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        for s in ("top", "left", "bottom", "right", "insideH", "insideV")
    )
    return f"<w:tblBorders>{sides}</w:tblBorders>"


def _column_widths(spec: Any, n_cols: int, box_w: int) -> list[int]:
    widths: list[int] = []
    if isinstance(spec, list) and spec:
        for i in range(n_cols):
            try:
                cm = float(spec[i]) if i < len(spec) else 0.0
            except (TypeError, ValueError):
                cm = 0.0
            widths.append(int(cm * EMU_PER_CM / EMU_PER_DXA) if cm > 0 else 0)
        known = sum(widths)
        missing = [i for i, w in enumerate(widths) if w == 0]
        if missing:
            rest = max(box_w - known, 567 * len(missing))
            for i in missing:
                widths[i] = rest // len(missing)
        total = sum(widths)
        if total > box_w:
            widths = [max(283, w * box_w // total) for w in widths]
    else:
        widths = [box_w // n_cols] * n_cols
    return widths


def resolve_image_path(raw: str, base_dir: Path | None) -> Path:
    candidates = [Path(raw).expanduser()]
    if "\\" in raw:
        candidates.append(Path(raw.replace("\\", "/")).expanduser())
    if base_dir is not None:
        candidates += [base_dir / c for c in list(candidates) if not c.is_absolute()]
    for cand in candidates:
        if cand.is_file():
            return cand
    raise FileNotFoundError(f"Image file not found: {raw}")


def _apply_paragraph_format(para: Paragraph, block: dict) -> None:
    a = block.get("align")
    if a in _ALIGN:
        para.alignment = _ALIGN[a]
    if block.get("keep_with_next"):
        para.paragraph_format.keep_with_next = True
    if block.get("first_line_indent") is False:
        _zero_first_line(para._p.get_or_add_pPr())


def _apply_run_format(run: Any, fmt: dict[str, Any]) -> None:
    if "bold" in fmt and fmt["bold"] is not None:
        run.bold = bool(fmt["bold"])
    if "italic" in fmt and fmt["italic"] is not None:
        run.italic = bool(fmt["italic"])
    if fmt.get("underline"):
        run.underline = True
    if fmt.get("strike"):
        run.font.strike = True
    if fmt.get("superscript"):
        run.font.superscript = True
    if fmt.get("subscript"):
        run.font.subscript = True
    color = fmt.get("color")
    if color:
        try:
            run.font.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
        except ValueError:
            pass
    size = fmt.get("size_pt", fmt.get("size"))
    if size:
        try:
            run.font.size = Pt(float(size))
        except (TypeError, ValueError):
            pass
    highlight = fmt.get("highlight")
    if highlight:
        try:
            run.font.highlight_color = WD_COLOR_INDEX[str(highlight).upper()]
        except KeyError:
            pass
    font = fmt.get("font")
    latin = fmt.get("latin_font") or font
    east = fmt.get("east_asia_font") or font
    if latin or east:
        set_rfonts(run._r.get_or_add_rPr(), latin=latin, east_asia=east)


__all__ = [
    "BLOCK_TYPES",
    "BlockWriter",
    "Cursor",
    "ListFactory",
    "StyleIndex",
    "clean_ppr",
    "clean_rpr",
    "resolve_image_path",
]
