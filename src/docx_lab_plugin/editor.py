"""Edit an existing ``.docx`` in place while keeping its layout and formatting.

All operations run on the live document in order; if any operation fails nothing is
written. New content copies its formatting from the surrounding paragraphs so it blends
in with the original typesetting.

Operations (``op`` field)::

    replace_text       find/replace across runs, formatting kept       {find, replace, regex?, match_case?, count?, scope?}
    insert             add blocks next to a paragraph/table/heading    {after|before|section_end|at, blocks, like?}
    replace_paragraph  swap one paragraph for new text or blocks       {target, text | blocks}
    delete             remove paragraph(s)/table                       {target, through?}
    set_cell           write into a table cell                         {table, row, col, text | blocks, mode?}
    add_table_row      append a row cloned from an existing row        {table, values, after_row?, copy_row?}
    delete_table_row   remove a table row                              {table, row}
    fill_form          fill cover blanks + table sections (templates)  {cover_fields?, sections?, keep_together_headings?}

Locators (``after``/``before``/``target``/``like``/``through``)::

    "some text"                                   first paragraph containing the text
    {"text": "...", "match": "contains|exact|startswith|regex", "occurrence": 2}
    {"heading": "第二章"}                          heading paragraphs only
    {"paragraph_index": 12}                       index from inspect_docx (top-level paragraphs)
    {"table_index": 0}                            a top-level table
"""

from __future__ import annotations

import copy
import re
from pathlib import Path
from typing import Any

from docx.oxml import OxmlElement
from lxml import etree
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .blocks import BlockWriter, Cursor, ListFactory, StyleIndex
from .form import fill_form
from .ooxml import (
    W_P,
    W_PPR,
    W_RPR,
    W_SECTPR,
    W_T,
    W_TBL,
    W_TC,
    W_TR,
    XML_SPACE,
    clean_text,
    dedupe_drawing_ids,
    ensure_cell_ends_with_paragraph,
    is_red_color_hex,
    iter_story_roots,
    lock_table_layout,
    open_document,
    paragraph_text,
    relax_row_height,
    resolve_output,
    run_is_red,
    save_document,
)

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = {"w": _W_NS}
_RUN_XPATH = (
    "./w:r | ./w:hyperlink/w:r | ./w:ins/w:r | ./w:smartTag/w:r | ./w:fldSimple/w:r"
    " | ./w:sdt/w:sdtContent/w:r | ./w:customXml/w:r"
)
_RUN_CONTENT_TAGS = {qn(t) for t in ("w:r", "w:hyperlink", "w:ins", "w:smartTag", "w:fldSimple",
                                     "w:sdt", "w:customXml", "w:del", "w:moveTo", "w:moveFrom")}
_SKIP_RUN_CHILDREN = {qn("w:rPr"), qn("w:lastRenderedPageBreak")}
_RUN_XP = etree.XPath(_RUN_XPATH, namespaces=_NS)
_BOUNDARY = "\x00"
_TXBX = qn("w:txbxContent")


class EditError(ValueError):
    pass


# --------------------------------------------------------------------------------------
# Locating
# --------------------------------------------------------------------------------------


class Locator:
    def __init__(self, doc: Any, styles: StyleIndex) -> None:
        self.doc = doc
        self.body = doc.element.body
        self.styles = styles

    def top_paragraphs(self) -> list[Any]:
        return [c for c in self.body if c.tag == W_P]

    def top_tables(self) -> list[Any]:
        return [c for c in self.body if c.tag == W_TBL]

    def _searchable_paragraphs(self) -> list[Any]:
        return [p for p in self.body.iter(W_P) if not any(a.tag == _TXBX for a in p.iterancestors())]

    def find(self, loc: Any, *, what: str = "target") -> Any:
        if isinstance(loc, str):
            loc = {"text": loc}
        if not isinstance(loc, dict):
            raise EditError(f"{what}: locator must be a string or object, got {type(loc).__name__}")
        occurrence = int(loc.get("occurrence", 1) or 1)
        if "paragraph_index" in loc:
            paras = self.top_paragraphs()
            idx = int(loc["paragraph_index"])
            if not 0 <= idx < len(paras):
                raise EditError(f"{what}: paragraph_index {idx} out of range (0..{len(paras) - 1})")
            return paras[idx]
        if "table_index" in loc:
            tables = self.top_tables()
            idx = int(loc["table_index"])
            if not 0 <= idx < len(tables):
                raise EditError(f"{what}: table_index {idx} out of range ({len(tables)} tables)")
            return tables[idx]
        heading_only = "heading" in loc
        needle = clean_text(loc.get("heading") if heading_only else loc.get("text", ""))
        if not needle.strip():
            raise EditError(f"{what}: empty locator text")
        mode = str(loc.get("match", "contains")).lower()
        test = _matcher(needle, mode)
        hits = 0
        for p in self._searchable_paragraphs():
            if heading_only and self.styles.heading_level(p) is None:
                continue
            if test(paragraph_text(p).strip()):
                hits += 1
                if hits == occurrence:
                    return p
        kind = "heading" if heading_only else "paragraph"
        if hits:
            raise EditError(f"{what}: only {hits} {kind}(s) match {needle!r}, occurrence {occurrence} requested")
        raise EditError(f"{what}: no {kind} matches {needle!r}")

    def section_end_cursor(self, heading_p: Any) -> tuple[Cursor, Any]:
        if heading_p.getparent() is not self.body:
            raise EditError("section_end: the heading must be a top-level paragraph")
        level = self.styles.heading_level(heading_p)
        if level is None:
            raise EditError("section_end: locator must point to a heading")
        last = heading_p
        sib = heading_p.getnext()
        while sib is not None and sib.tag != W_SECTPR:
            if sib.tag == W_P:
                lv = self.styles.heading_level(sib)
                if lv is not None and lv <= level:
                    break
            last = sib
            sib = sib.getnext()
        # Keep new content in the heading's section: step back over an empty section-break paragraph.
        while (
            last is not heading_p
            and last.tag == W_P
            and last.find(f"{W_PPR}/{W_SECTPR}") is not None
            and not paragraph_text(last).strip()
        ):
            last = last.getprevious()
        return Cursor(after=last), last


def _matcher(needle: str, mode: str):
    if mode == "exact":
        return lambda s: s == needle
    if mode == "startswith":
        return lambda s: s.startswith(needle)
    if mode == "regex":
        try:
            rx = re.compile(needle)
        except re.error as exc:
            raise EditError(f"Invalid regex {needle!r}: {exc}") from exc
        return lambda s: rx.search(s) is not None
    return lambda s: needle in s


def _is_body_like(p: Any, styles: StyleIndex) -> bool:
    if p.tag != W_P or not paragraph_text(p).strip():
        return False
    if styles.heading_level(p) is not None:
        return False
    p_pr = p.find(W_PPR)
    if p_pr is not None:
        if p_pr.find(qn("w:numPr")) is not None:
            return False
        jc = p_pr.find(qn("w:jc"))
        if jc is not None and jc.get(qn("w:val")) in ("center", "right", "end"):
            return False
    return not all(run_is_red(r) for r in p.findall(qn("w:r")) if paragraph_text(r).strip())


def _first_text_rpr(p: Any, *, skip_red: bool = True) -> Any | None:
    for r in _RUN_XP(p):
        if paragraph_text(r).strip() and not (skip_red and run_is_red(r)):
            return r.find(W_RPR)
    return None


def reference_style(anchor: Any, styles: StyleIndex, prefer_after: bool = True) -> tuple[Any | None, Any | None]:
    """Find a nearby body paragraph whose formatting new content should copy."""
    tc = next(anchor.iterancestors(W_TC), None) if anchor.tag != W_TC else anchor
    if tc is not None:
        pool = tc.findall(W_P)
        cands = [p for p in pool if _is_body_like(p, styles)] or [p for p in pool if paragraph_text(p).strip()]
        if cands:
            return cands[-1].find(W_PPR), _first_text_rpr(cands[-1])
        return None, None
    if anchor.tag == W_P and _is_body_like(anchor, styles):
        return anchor.find(W_PPR), _first_text_rpr(anchor)

    def scan(step: str) -> Any | None:
        node = getattr(anchor, step)()
        for _ in range(60):
            if node is None:
                return None
            if _is_body_like(node, styles):
                return node
            node = getattr(node, step)()
        return None

    first, second = ("getnext", "getprevious") if prefer_after else ("getprevious", "getnext")
    ref = scan(first)
    if ref is None:
        ref = scan(second)
    if ref is None:
        return None, None
    return ref.find(W_PPR), _first_text_rpr(ref)


# --------------------------------------------------------------------------------------
# Text replacement
# --------------------------------------------------------------------------------------


def _tokens(p: Any) -> tuple[str, list[tuple[Any, int, int]]]:
    parts: list[str] = []
    tokens: list[tuple[Any, int, int]] = []
    pos = 0
    for r in _RUN_XP(p):
        for child in r:
            if child.tag == W_T:
                txt = child.text or ""
                tokens.append((child, pos, pos + len(txt)))
                parts.append(txt)
                pos += len(txt)
            elif child.tag not in _SKIP_RUN_CHILDREN:
                parts.append(_BOUNDARY)
                pos += 1
        parts.append("")
    return "".join(parts), tokens


def _set_t(t_el: Any, text: str) -> None:
    t_el.text = text
    if text != text.strip():
        t_el.set(XML_SPACE, "preserve")


def replace_in_paragraph(p: Any, pattern: re.Pattern, repl: str, limit: int, expand: bool = False) -> int:
    text, tokens = _tokens(p)
    matches = [m for m in pattern.finditer(text) if m.end() > m.start() and _BOUNDARY not in m.group(0)]
    if limit > 0:
        matches = matches[:limit]
    for m in reversed(matches):
        ms, me = m.start(), m.end()
        new = m.expand(repl) if expand else repl
        hit = [(t, s, e) for (t, s, e) in tokens if s < me and e > ms]
        if not hit:
            continue
        t0, s0, _ = hit[0]
        txt0 = t0.text or ""
        if len(hit) == 1:
            _set_t(t0, txt0[: ms - s0] + new + txt0[me - s0 :])
            continue
        _set_t(t0, txt0[: ms - s0] + new)
        for t, _, _ in hit[1:-1]:
            t.text = ""
        tl, sl, _ = hit[-1]
        _set_t(tl, (tl.text or "")[me - sl :])
    return len(matches)


# --------------------------------------------------------------------------------------
# Editor
# --------------------------------------------------------------------------------------


class _Editor:
    def __init__(self, doc: Any, base_dir: Path | None) -> None:
        self.doc = doc
        self.base_dir = base_dir
        self.styles = StyleIndex(doc)
        self.lists = ListFactory(doc)
        self.loc = Locator(doc, self.styles)
        self.touched_tables: list[Any] = []

    def _touch(self, el: Any) -> None:
        for tbl in el.iterancestors(W_TBL):
            if not any(t is tbl for t in self.touched_tables):
                self.touched_tables.append(tbl)
        for tr in el.iterancestors(W_TR):
            relax_row_height(tr)

    def _writer(self, cursor: Cursor, ref: tuple[Any | None, Any | None]) -> BlockWriter:
        return BlockWriter(
            self.doc, cursor, body_ppr=ref[0], body_rpr=ref[1],
            styles=self.styles, lists=self.lists, base_dir=self.base_dir,
        )

    # ---- ops --------------------------------------------------------------------------

    def op_replace_text(self, op: dict) -> dict:
        find = clean_text(op.get("find", ""))
        if not find:
            raise EditError("replace_text: 'find' is required")
        repl = clean_text(op.get("replace", ""))
        if "\n" in repl:
            raise EditError("replace_text: 'replace' must be single-line; use replace_paragraph for multi-line text")
        flags = 0 if op.get("match_case", True) else re.IGNORECASE
        is_regex = bool(op.get("regex"))
        try:
            pattern = re.compile(find if is_regex else re.escape(find), flags)
        except re.error as exc:
            raise EditError(f"replace_text: invalid regex {find!r}: {exc}") from exc
        limit = int(op.get("count", 0) or 0)
        if limit < 0:
            raise EditError("replace_text: 'count' must be >= 0 (0 = replace all)")
        scope = str(op.get("scope", "all")).lower()
        roots = list(iter_story_roots(self.doc))
        if scope == "body":
            roots = roots[:1]
        elif scope in ("headers_footers", "header_footer"):
            roots = roots[1:]
        elif scope != "all":
            raise EditError(f"replace_text: unknown scope {scope!r} (use all, body or headers_footers)")
        total = 0
        for root in roots:
            for p in root.iter(W_P):
                if not is_regex and flags == 0 and find not in paragraph_text(p):
                    continue
                try:
                    n = replace_in_paragraph(p, pattern, repl, limit - total if limit else 0, expand=is_regex)
                except (re.error, IndexError) as exc:
                    raise EditError(f"replace_text: bad replacement template {repl!r}: {exc}") from exc
                if n:
                    total += n
                    self._touch(p)
                if limit and total >= limit:
                    break
            if limit and total >= limit:
                break
        return {"replacements": total}

    def op_insert(self, op: dict) -> dict:
        blocks = op.get("blocks")
        if blocks is None and "text" in op:
            blocks = [{"type": "paragraph", "text": op["text"]}]
        if not blocks:
            raise EditError("insert: 'blocks' is required")
        if "after" in op:
            anchor = self.loc.find(op["after"], what="after")
            cursor, ref_anchor, prefer_after = Cursor(after=anchor), anchor, False
        elif "before" in op:
            anchor = self.loc.find(op["before"], what="before")
            cursor, ref_anchor, prefer_after = Cursor(before=anchor), anchor, True
        elif "section_end" in op:
            loc = op["section_end"]
            if isinstance(loc, str):
                loc = {"heading": loc}
            heading = self.loc.find(loc, what="section_end")
            cursor, ref_anchor = self.loc.section_end_cursor(heading)
            prefer_after = False
        elif op.get("at") in ("start", "end"):
            body = self.doc.element.body
            if op["at"] == "end":
                cursor = Cursor(container=body)
                tops = [c for c in body if c.tag in (W_P, W_TBL)]
                ref_anchor = tops[-1] if tops else None
                prefer_after = False
            else:
                first = next((c for c in body if c.tag in (W_P, W_TBL)), None)
                cursor = Cursor(before=first) if first is not None else Cursor(container=body)
                ref_anchor, prefer_after = first, True
        else:
            raise EditError("insert: one of 'after', 'before', 'section_end' or 'at' is required")
        if "like" in op:
            like = self.loc.find(op["like"], what="like")
            ref = (like.find(W_PPR), _first_text_rpr(like))
        elif ref_anchor is not None:
            ref = reference_style(ref_anchor, self.styles, prefer_after=prefer_after)
        else:
            ref = (None, None)
        writer = self._writer(cursor, ref)
        created = writer.write(blocks)
        if created:
            self._touch(created[0])
        return {"inserted_elements": len(created), "images": writer.images}

    def op_replace_paragraph(self, op: dict) -> dict:
        target = self.loc.find(op.get("target"), what="target")
        if target.tag != W_P:
            raise EditError("replace_paragraph: target must be a paragraph")
        if "text" in op and not op.get("blocks"):
            r_pr = _first_text_rpr(target)
            r_pr = copy.deepcopy(r_pr) if r_pr is not None else None
            for child in list(target):
                if child.tag in _RUN_CONTENT_TAGS:
                    target.remove(child)
            writer = self._writer(Cursor(after=target), (None, None))
            writer.add_runs(Paragraph(target, self.doc._body), op["text"], r_pr)
            self._touch(target)
            return {"replaced": 1}
        blocks = op.get("blocks")
        if not blocks:
            raise EditError("replace_paragraph: provide 'text' or 'blocks'")
        ref = (target.find(W_PPR), _first_text_rpr(target)) if _is_body_like(target, self.styles) else \
            reference_style(target, self.styles)
        writer = self._writer(Cursor(before=target), ref)
        created = writer.write(blocks)
        self._remove(target)
        if created:
            self._touch(created[0])
        return {"inserted_elements": len(created), "images": writer.images}

    def _remove(self, el: Any) -> None:
        parent = el.getparent()
        if parent is None:
            return
        if el.tag == W_P and el.find(f"{W_PPR}/{W_SECTPR}") is not None:
            for child in list(el):  # keep the section break, drop its content
                if child.tag != W_PPR:
                    el.remove(child)
            return
        parent.remove(el)
        if parent.tag == W_TC:
            ensure_cell_ends_with_paragraph(parent)

    def op_delete(self, op: dict) -> dict:
        target = self.loc.find(op.get("target"), what="target")
        if "through" not in op:
            self._touch(target)
            self._remove(target)
            return {"deleted": 1}
        end = self.loc.find(op["through"], what="through")
        if end.getparent() is not target.getparent():
            raise EditError("delete: 'target' and 'through' must be in the same container")
        doomed = [target]
        node = target
        while node is not end:
            node = node.getnext()
            if node is None:
                raise EditError("delete: 'through' must come after 'target'")
            if node.tag in (W_P, W_TBL):
                doomed.append(node)
        self._touch(target)
        for el in doomed:
            self._remove(el)
        return {"deleted": len(doomed)}

    def _cell(self, op: dict) -> tuple[Any, Any, Any]:
        tables = self.loc.top_tables()
        try:
            t_idx, r_idx = int(op["table"]), int(op["row"])
        except (KeyError, TypeError, ValueError):
            raise EditError("table and row (integers) are required") from None
        if not 0 <= t_idx < len(tables):
            raise EditError(f"table {t_idx} out of range ({len(tables)} tables)")
        tbl = tables[t_idx]
        rows = tbl.findall(W_TR)
        if not -len(rows) <= r_idx < len(rows):
            raise EditError(f"row {r_idx} out of range (table {t_idx} has {len(rows)} rows)")
        tr = rows[r_idx]
        if "col" not in op:
            return tbl, tr, None
        cells = tr.findall(W_TC)
        c_idx = int(op["col"])
        if not -len(cells) <= c_idx < len(cells):
            raise EditError(f"col {c_idx} out of range (row {r_idx} has {len(cells)} cells)")
        return tbl, tr, cells[c_idx]

    def op_set_cell(self, op: dict) -> dict:
        _, _, tc = self._cell(op)
        if tc is None:
            raise EditError("set_cell: 'col' is required")
        mode = str(op.get("mode", "replace")).lower()
        paras = tc.findall(W_P)
        ref_p = next((p for p in paras if paragraph_text(p).strip()), paras[0] if paras else None)
        p_pr = ref_p.find(W_PPR) if ref_p is not None else None
        raw_rpr = _first_text_rpr(ref_p) if ref_p is not None else None
        if raw_rpr is None and ref_p is not None:  # only a red hint: keep its font/size, drop the red
            raw_rpr = _first_text_rpr(ref_p, skip_red=False)
        blocks = op.get("blocks")
        if mode == "append":
            last = tc.findall(W_P)[-1] if paras else None
            cursor = Cursor(after=last) if last is not None else Cursor(container=tc)
            writer = self._writer(cursor, (p_pr, raw_rpr))
            created = writer.write(blocks if blocks else [{"type": "paragraph", "text": op.get("text", "")}])
            self._touch(tc.findall(W_P)[0])
            return {"inserted_elements": len(created)}
        # replace
        for child in list(tc):
            if child.tag in (W_P, W_TBL):
                tc.remove(child)
        p0 = OxmlElement("w:p")
        if p_pr is not None:
            p0.append(copy.deepcopy(p_pr))
        tc.append(p0)
        if blocks:
            writer = self._writer(Cursor(after=p0), (p_pr, raw_rpr))
            created = writer.write(blocks)
            if created and p0.getnext() is not None:
                tc.remove(p0)
            ensure_cell_ends_with_paragraph(tc)
            self._touch(tc.findall(W_P)[0])
            return {"inserted_elements": len(created)}
        r_pr = copy.deepcopy(raw_rpr) if raw_rpr is not None else None
        if r_pr is not None:
            col = r_pr.find(qn("w:color"))
            if col is not None and is_red_color_hex(col.get(qn("w:val"))):
                r_pr.remove(col)

        self._writer(Cursor(after=p0), (None, None)).add_runs(
            Paragraph(p0, self.doc._body), op.get("text", ""), r_pr
        )
        self._touch(p0)
        return {"written": True}

    def op_add_table_row(self, op: dict) -> dict:
        tables = self.loc.top_tables()
        t_idx = int(op.get("table", 0))
        if not 0 <= t_idx < len(tables):
            raise EditError(f"table {t_idx} out of range ({len(tables)} tables)")
        tbl = tables[t_idx]
        rows = tbl.findall(W_TR)
        after = int(op.get("after_row", len(rows) - 1))
        tpl_idx = int(op.get("copy_row", after))
        if not -len(rows) <= after < len(rows) or not -len(rows) <= tpl_idx < len(rows):
            raise EditError(f"row index out of range (table {t_idx} has {len(rows)} rows)")
        new_tr = copy.deepcopy(rows[tpl_idx])
        tr_pr = new_tr.find(qn("w:trPr"))
        if tr_pr is not None:
            for tag in ("w:tblHeader", "w:cnfStyle"):
                for el in tr_pr.findall(qn(tag)):
                    tr_pr.remove(el)
        values = op.get("values") or []
        if not isinstance(values, list):
            raise EditError("add_table_row: 'values' must be an array")

        for i, tc in enumerate(new_tr.findall(W_TC)):
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is not None:
                for vm in tc_pr.findall(qn("w:vMerge")):
                    tc_pr.remove(vm)
            paras = tc.findall(W_P)
            ref_p = next((p for p in paras if paragraph_text(p).strip()), paras[0] if paras else None)
            r_pr = _first_text_rpr(ref_p) if ref_p is not None else None
            if r_pr is None and ref_p is not None:
                r_pr = _first_text_rpr(ref_p, skip_red=False)
            r_pr = copy.deepcopy(r_pr) if r_pr is not None else None
            if r_pr is not None:
                col = r_pr.find(qn("w:color"))
                if col is not None and is_red_color_hex(col.get(qn("w:val"))):
                    r_pr.remove(col)
            p_pr = ref_p.find(W_PPR) if ref_p is not None else None
            for child in list(tc):
                if child.tag in (W_P, W_TBL):
                    tc.remove(child)
            p = OxmlElement("w:p")
            if p_pr is not None:
                p.append(copy.deepcopy(p_pr))
            tc.append(p)
            val = values[i] if i < len(values) else ""
            if isinstance(val, dict):
                content = val.get("runs") or val.get("text", "")
            else:
                content = "" if val is None else val
            self._writer(Cursor(after=p), (None, None)).add_runs(Paragraph(p, self.doc._body), content, r_pr)
        rows[after].addnext(new_tr)
        relax_row_height(new_tr)
        if not any(t is tbl for t in self.touched_tables):
            self.touched_tables.append(tbl)
        return {"rows": len(rows) + 1}

    def op_delete_table_row(self, op: dict) -> dict:
        tbl, tr, _ = self._cell({k: v for k, v in op.items() if k != "col"})
        rows = tbl.findall(W_TR)
        if len(rows) <= 1:
            raise EditError("delete_table_row: cannot delete the only row; delete the table instead")
        tbl.remove(tr)
        return {"rows": len(rows) - 1}

    def op_fill_form(self, op: dict) -> dict:
        result = fill_form(
            self.doc,
            cover_fields=op.get("cover_fields"),
            sections=op.get("sections"),
            keep_together_headings=op.get("keep_together_headings"),
            isolate_cover=bool(op.get("isolate_cover", True)),
            base_dir=self.base_dir,
            styles=self.styles,
            lists=self.lists,
        )
        return result


def apply_operations(doc: Any, operations: list[dict], base_dir: Path | None = None) -> list[dict]:
    """Apply ``operations`` to an open document (no saving). Returns per-op results."""
    if isinstance(operations, dict):
        operations = [operations]
    if not isinstance(operations, list) or not operations:
        raise EditError("operations must be a non-empty array")
    editor = _Editor(doc, base_dir)
    results = []
    for i, op in enumerate(operations):
        if not isinstance(op, dict) or not op.get("op"):
            raise EditError(f"operation #{i}: must be an object with an 'op' field")
        name = str(op["op"]).strip().lower()
        handler = getattr(editor, f"op_{name}", None)
        if handler is None:
            raise EditError(
                f"operation #{i}: unknown op {name!r}. Supported: replace_text, insert, replace_paragraph, "
                "delete, set_cell, add_table_row, delete_table_row, fill_form"
            )
        try:
            results.append({"op": name, **handler(op)})
        except FileNotFoundError as exc:
            raise FileNotFoundError(f"operation #{i} ({name}): {exc}") from exc
        except ValueError as exc:
            raise EditError(f"operation #{i} ({name}): {exc}") from exc
        except (TypeError, AttributeError, KeyError, IndexError) as exc:
            raise EditError(f"operation #{i} ({name}): malformed operation ({exc})") from exc
    for tbl in editor.touched_tables:
        lock_table_layout(tbl)
    dedupe_drawing_ids(doc)
    return results


def edit_docx(
    input_path: str | Path,
    operations: list[dict] | dict,
    output_path: str | Path | None = None,
    *,
    overwrite: bool = False,
    base_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Apply edit ``operations`` to ``input_path`` and save to ``output_path``.

    ``output_path`` defaults to ``<name>_edited.docx`` next to the input. Writing over the
    input requires ``overwrite=True``. Relative image paths resolve against ``base_dir``
    (default: the input file's folder).
    """
    src = Path(input_path).expanduser()
    doc = open_document(src)
    dst = resolve_output(src, output_path or src.with_name(f"{src.stem}_edited.docx"), overwrite)
    results = apply_operations(doc, operations, Path(base_dir) if base_dir else src.parent)
    save_document(doc, dst)
    return {"output_path": str(dst), "results": results}


__all__ = ["EditError", "apply_operations", "edit_docx", "reference_style"]
