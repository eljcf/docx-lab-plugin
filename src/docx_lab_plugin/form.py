"""Form filling for structured templates (e.g. university lab reports).

Two kinds of slots are filled in place, keeping every bit of the template's formatting:

* **Cover fields** — ``标签：____`` blanks in the paragraphs before the first table,
  including fragmented runs, multi-slot lines and colons trapped inside underlined runs.
* **Table sections** — a table cell whose first paragraph is a heading such as
  ``实验步骤与结果：``; everything below the heading (including red hint text) is
  replaced by the given content blocks.
"""

from __future__ import annotations

import copy
import re
from pathlib import Path
from typing import Any

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph

from .blocks import BlockWriter, Cursor, ListFactory, StyleIndex
from .ooxml import (
    P_PR_ORDER,
    SECT_PR_ORDER,
    TR_PR_ORDER,
    W_P,
    W_RPR,
    W_TBL,
    W_TC,
    W_TR,
    clean_text,
    copy_missing_fonts,
    ensure_ul_trail_space,
    insert_in_schema_order,
    is_red_color_hex,
    lock_table_layout,
    paragraph_text,
    relax_row_height,
    run_is_red,
)

# Chinese/mixed labels (2..20 chars) or short multi-word English labels followed by a colon,
# excluding URLs (http://) and Windows paths.
LABEL_RE = re.compile(
    r"((?:[A-Za-z][A-Za-z0-9_-]*(?: [A-Za-z0-9_-]+){1,3})"
    r"|(?:[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z0-9_-]{1,19}))[：:](?![/\\])"
)
BLANK_CHARS = " \t\r\n\u00a0\u3000_"
DEFAULT_KEEP_TOGETHER = ("指导教师批阅意见", "教师批阅意见", "教师评语", "备注")
_PREFERRED_DNA = ("原理", "目的", "要求", "内容", "环境", "概述", "简介")
_SKIP_DNA = ("批阅", "签字", "评语", "备注", "成绩")
_PLAIN_RUN_CHILDREN = {qn(t) for t in ("w:rPr", "w:t", "w:tab", "w:br", "w:lastRenderedPageBreak")}


def normalize_key(text: str) -> str:
    return re.sub(r"[\s\u3000]+", "", str(text)).rstrip("：:")


def _visual_width(text: str) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in text)


def _pad(val: str, target: int, min_pad: int) -> str:
    rem = target - _visual_width(val)
    if rem >= 2 * min_pad:
        left = rem // 2
        return " " * left + val + " " * (rem - left)
    return " " * min_pad + val + " " * min_pad


def _clear_red(r_pr: Any | None) -> None:
    if r_pr is None:
        return
    col = r_pr.find(qn("w:color"))
    if col is not None and is_red_color_hex(col.get(qn("w:val"))):
        r_pr.remove(col)


def cover_paragraphs(doc: Any) -> list[Paragraph]:
    """Top-level paragraphs that precede the first table (the cover page)."""
    out = []
    for child in doc.element.body:
        if child.tag == W_TBL:
            break
        if child.tag == W_P:
            out.append(Paragraph(child, doc._body))
    return out


def _is_plain_paragraph(p_el: Any) -> bool:
    for child in p_el:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:proofErr")):
            continue
        if child.tag != qn("w:r"):
            return False
        if any(gc.tag not in _PLAIN_RUN_CHILDREN for gc in child):
            return False
    return True


# --------------------------------------------------------------------------------------
# Cover fields
# --------------------------------------------------------------------------------------


def _fill_cover_paragraph(paragraph: Paragraph, values: dict[str, str]) -> list[str]:
    runs = paragraph.runs
    if not runs:
        return []
    filled: list[str] = []

    if any(bool(r.underline) for r in runs):
        active: str | None = None
        buffer = ""
        last_plain: int | None = None
        slots: list[dict[str, Any]] = []
        i = 0
        while i < len(runs):
            r = runs[i]
            if not bool(r.underline):
                txt = r.text or ""
                buffer += txt
                if txt or last_plain is None:
                    last_plain = i
                matches = list(LABEL_RE.finditer(buffer))
                if matches and buffer[matches[-1].end():].strip(BLANK_CHARS) == "":
                    cand = matches[-1].group(1).strip()
                    active = cand if cand in values else None
                i += 1
                continue

            group = [i]
            j = i + 1
            while j < len(runs) and bool(runs[j].underline):
                group.append(j)
                j += 1

            lift_from: int | None = None
            if active is None and buffer.rstrip():
                first = next((k for k in group if runs[k].text), None)
                if first is not None:
                    ul_txt = runs[first].text
                    if (
                        ul_txt[0] in "：:"
                        and not ul_txt.startswith(("://", ":\\"))
                        and buffer.rstrip()[-1] not in "：:"
                    ):
                        combined = buffer + ul_txt[0]
                        matches = list(LABEL_RE.finditer(combined))
                        if matches and combined[matches[-1].end():].strip(BLANK_CHARS) == "":
                            cand = matches[-1].group(1).strip()
                            if cand in values and last_plain is not None:
                                active, lift_from = cand, first

            if active is not None:
                if lift_from is not None and last_plain is not None:
                    lifted = runs[lift_from].text
                    runs[last_plain].text = (runs[last_plain].text or "") + lifted[0]
                    runs[lift_from].text = lifted[1:]
                slots.append(
                    {
                        "label": active,
                        "val": values[active],
                        "group": group,
                        "label_run": last_plain,
                        "orig": sum(_visual_width(runs[k].text or "") for k in group),
                    }
                )
            active = None
            buffer = ""
            i = j

        multi = len(slots) > 1 or (len(slots) == 1 and len(LABEL_RE.findall(paragraph.text)) > 1)
        min_pad = 1 if multi else 2
        for s in slots:
            s["min"] = _visual_width(s["val"]) + 2 * min_pad
            s["target"] = max(s["orig"], s["min"])
        overflow = sum(s["target"] - s["orig"] for s in slots)
        if overflow > 0 and len(slots) > 1:
            for donor in sorted(slots, key=lambda s: s["target"] - s["min"], reverse=True):
                if overflow <= 0:
                    break
                take = min(donor["target"] - donor["min"], overflow)
                if take > 0:
                    donor["target"] -= take
                    overflow -= take

        for s in slots:
            first_run = runs[s["group"][0]]
            first_run.text = _pad(s["val"], s["target"], min_pad)
            if s["label_run"] is not None:
                copy_missing_fonts(first_run._r, runs[s["label_run"]]._r)
            for k in s["group"][1:]:
                runs[k].text = ""
            filled.append(s["label"])

        # Trailing label with no underline run after it: append an underlined value run.
        if active is not None and last_plain is not None:
            tail = runs[last_plain]
            tail_txt = tail.text or ""
            colon = max(tail_txt.rfind("："), tail_txt.rfind(":"))
            if colon >= 0 and tail_txt[colon + 1:].strip(BLANK_CHARS) == "":
                tail.text = tail_txt[: colon + 1]
            new_r = copy.deepcopy(tail._r)
            for child in list(new_r):
                if child.tag != W_RPR:
                    new_r.remove(child)
            tail._r.addnext(new_r)
            new_run = type(tail)(new_r, paragraph)
            _clear_red(new_r.find(W_RPR))
            new_run.text = f"  {values[active]}  "
            new_run.underline = True
            filled.append(active)
        return filled

    # No underline at all: rebuild the paragraph as label + underlined value runs.
    text = paragraph.text
    matches = list(LABEL_RE.finditer(text))
    if not any(m.group(1).strip() in values for m in matches):
        return []
    if not _is_plain_paragraph(paragraph._p):
        return []  # contains images/fields/hyperlinks: never destroy them

    ref = None
    for r in runs:
        if (r.text or "").strip() and r._r.find(W_RPR) is not None:
            ref = copy.deepcopy(r._r.find(W_RPR))
            break
    if ref is None and runs[0]._r.find(W_RPR) is not None:
        ref = copy.deepcopy(runs[0]._r.find(W_RPR))
    _clear_red(ref)
    for r in list(runs):
        r._r.getparent().remove(r._r)

    def add(txt: str, underline: bool = False) -> None:
        if not txt:
            return
        nr = paragraph.add_run()
        if ref is not None:
            nr._r.insert(0, copy.deepcopy(ref))
        nr.text = txt
        if underline:
            nr.underline = True

    if matches[0].start() > 0:
        add(text[: matches[0].start()])
    for idx, m in enumerate(matches):
        label = m.group(1).strip()
        nxt = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        add(m.group(0))
        if label in values:
            add(f"  {values[label]}  ", underline=True)
            if idx + 1 < len(matches):
                add(" ")
            filled.append(label)
        else:
            add(text[m.end():nxt])
    return filled


# --------------------------------------------------------------------------------------
# Table sections
# --------------------------------------------------------------------------------------


def _tc_paragraphs(tc: Any) -> list[Any]:
    return tc.findall(W_P)


def _style_dna(tbl: Any) -> tuple[Any | None, Any | None]:
    """Clone pPr/rPr of an existing non-red body paragraph in ``tbl`` (preferring 原理/目的…)."""
    preferred, fallback = [], []
    for tr in tbl.findall(W_TR):
        for tc in tr.findall(W_TC):
            paras = _tc_paragraphs(tc)
            if len(paras) < 2:
                continue
            heading = paragraph_text(paras[0]).strip()
            if any(s in heading for s in _SKIP_DNA):
                continue
            body = next(
                (
                    p for p in paras[1:]
                    if paragraph_text(p).strip() and not any(run_is_red(r) for r in p.findall(qn("w:r")))
                ),
                None,
            )
            if body is not None:
                (preferred if any(k in heading for k in _PREFERRED_DNA) else fallback).append(body)
    for p in preferred + fallback:
        p_pr = p.find(qn("w:pPr"))
        r_pr = next(
            (r.find(W_RPR) for r in p.findall(qn("w:r")) if paragraph_text(r).strip() and r.find(W_RPR) is not None),
            None,
        )
        if p_pr is not None or r_pr is not None:
            return p_pr, r_pr
    return None, None


def _lab_fallback_style() -> tuple[Any, Any]:
    p_pr = parse_xml(
        f'<w:pPr {nsdecls("w")}><w:spacing w:before="0" w:after="80" w:line="324" w:lineRule="auto"/>'
        '<w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr>'
    )
    r_pr = parse_xml(
        f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
        'w:eastAsia="宋体" w:cs="Times New Roman"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
    )
    return p_pr, r_pr


def _strip_red_hint_runs(heading_p: Any) -> None:
    runs = heading_p.findall(qn("w:r"))
    if any(paragraph_text(r).strip() and not run_is_red(r) for r in runs):
        for r in runs:
            if run_is_red(r):
                heading_p.remove(r)


def _set_keep_next(p_el: Any) -> None:
    p_pr = p_el.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        p_el.insert(0, p_pr)
    if p_pr.find(qn("w:keepNext")) is None:
        insert_in_schema_order(p_pr, OxmlElement("w:keepNext"), P_PR_ORDER)


# --------------------------------------------------------------------------------------
# Cover isolation (section break between cover and first table)
# --------------------------------------------------------------------------------------


def _cover_has_break(body: Any) -> tuple[bool, bool]:
    children = list(body)
    first_tbl = next((i for i, el in enumerate(children) if el.tag == W_TBL), None)
    if not first_tbl:
        return False, True
    last_content = None
    for i in range(first_tbl):
        el = children[i]
        if "".join(el.itertext()).strip() or el.find(f".//{qn('w:drawing')}") is not None:
            last_content = i
    if last_content is None:
        return False, True
    for el in children[last_content:first_tbl]:
        for br in el.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                return True, True
        if el.find(f".//{qn('w:sectPr')}") is not None:
            return True, True
    first_p = children[first_tbl].find(f".//{qn('w:p')}")
    if first_p is not None:
        pbb = first_p.find(f"{qn('w:pPr')}/{qn('w:pageBreakBefore')}")
        if pbb is not None and (pbb.get(qn("w:val")) or "true").lower() not in ("0", "false"):
            return True, True
    return True, False


def _isolate_cover(doc: Any) -> bool:
    body = doc.element.body
    has_cover, has_break = _cover_has_break(body)
    if not has_cover or has_break:
        return False
    children = list(body)
    first_tbl = next(i for i, el in enumerate(children) if el.tag == W_TBL)
    prev = children[first_tbl - 1]
    body_sect = body.find(qn("w:sectPr"))
    if body_sect is None:
        br_p = OxmlElement("w:p")
        br_r = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        br_r.append(br)
        br_p.append(br_r)
        children[first_tbl].addprevious(br_p)
        return True
    # A nextPage section break avoids the phantom blank page WPS renders after a
    # trailing <w:br w:type="page"/> that precedes a multi-page table.
    cover_sect = copy.deepcopy(body_sect)
    for t in cover_sect.findall(qn("w:type")):
        cover_sect.remove(t)
    t_el = OxmlElement("w:type")
    t_el.set(qn("w:val"), "nextPage")
    insert_in_schema_order(cover_sect, t_el, SECT_PR_ORDER)
    title_pg = body_sect.find(qn("w:titlePg"))
    if title_pg is not None:
        body_sect.remove(title_pg)
        for tag in ("w:headerReference", "w:footerReference"):
            for ref in body_sect.findall(qn(tag)):
                if ref.get(qn("w:type")) == "first":
                    body_sect.remove(ref)
    pg_num = body_sect.find(qn("w:pgNumType"))
    if pg_num is not None and qn("w:start") in pg_num.attrib:
        del pg_num.attrib[qn("w:start")]
    if prev.tag == W_P:
        target = prev
    else:
        target = OxmlElement("w:p")
        children[first_tbl].addprevious(target)
    p_pr = target.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        target.insert(0, p_pr)
    old = p_pr.find(qn("w:sectPr"))
    if old is not None:
        p_pr.remove(old)
    insert_in_schema_order(p_pr, cover_sect, P_PR_ORDER)
    return True


# --------------------------------------------------------------------------------------
# Public entry
# --------------------------------------------------------------------------------------


def fill_form(
    doc: Any,
    *,
    cover_fields: dict[str, Any] | None = None,
    sections: dict[str, Any] | None = None,
    keep_together_headings: list[str] | None = None,
    isolate_cover: bool = True,
    base_dir: Path | None = None,
    styles: StyleIndex | None = None,
    lists: ListFactory | None = None,
) -> dict[str, Any]:
    """Fill cover blanks and table sections of ``doc`` in place. Returns a summary."""
    if cover_fields is not None and not isinstance(cover_fields, dict):
        raise ValueError("cover_fields must be an object of label -> value")
    if sections is not None and not isinstance(sections, dict):
        raise ValueError("sections must be an object of heading -> blocks")
    values = {
        normalize_key(k): clean_text(v) for k, v in (cover_fields or {}).items() if v is not None
    }
    sec_map: dict[str, list[Any]] = {}
    for k, v in (sections or {}).items():
        if not isinstance(v, list):
            raise ValueError(f"Section {k!r} must be an array of blocks")
        sec_map[normalize_key(k)] = v
    keep_kw = [normalize_key(h) for h in (keep_together_headings or DEFAULT_KEEP_TOGETHER) if str(h).strip()]
    styles = styles or StyleIndex(doc)
    lists = lists or ListFactory(doc)

    filled_cover: list[str] = []
    for para in cover_paragraphs(doc) if values else []:
        if "：" not in para.text and ":" not in para.text:
            continue
        for label in _fill_cover_paragraph(para, values):
            if label not in filled_cover:
                filled_cover.append(label)
    if filled_cover:
        ensure_ul_trail_space(doc)

    filled_sections: list[str] = []
    images = 0
    for tbl in doc.element.body.findall(W_TBL) if sec_map else []:
        dna_ppr, dna_rpr = _style_dna(tbl)
        if dna_ppr is None and dna_rpr is None:
            dna_ppr, dna_rpr = _lab_fallback_style()
        ea = None
        if dna_rpr is not None:
            fonts = dna_rpr.find(qn("w:rFonts"))
            ea = fonts.get(qn("w:eastAsia")) if fonts is not None else None
        touched = False
        for tr in tbl.findall(W_TR):
            row_touched = False
            row_keep = False
            for tc in tr.findall(W_TC):
                paras = _tc_paragraphs(tc)
                if not paras:
                    continue
                heading = paragraph_text(paras[0]).strip()
                key = normalize_key(heading)
                if any(kw and kw in key for kw in keep_kw):
                    row_keep = True
                if key not in sec_map:
                    continue
                _strip_red_hint_runs(paras[0])
                for p in paras[1:]:
                    tc.remove(p)
                writer = BlockWriter(
                    doc,
                    Cursor(after=paras[0]),
                    body_ppr=dna_ppr,
                    body_rpr=dna_rpr,
                    styles=styles,
                    lists=lists,
                    base_dir=base_dir,
                    code_east_asia=ea,
                )
                writer.write(sec_map[key])
                images += writer.images
                if writer.created:
                    _set_keep_next(paras[0])
                row_touched = touched = True
                if key not in filled_sections:
                    filled_sections.append(key)
            tr_pr = tr.find(qn("w:trPr"))
            if row_touched:
                relax_row_height(tr)
                if tr_pr is not None:
                    for cs in tr_pr.findall(qn("w:cantSplit")):
                        tr_pr.remove(cs)
            elif row_keep:
                if tr_pr is None:
                    tr_pr = OxmlElement("w:trPr")
                    tr.insert(0, tr_pr)
                if tr_pr.find(qn("w:cantSplit")) is None:
                    insert_in_schema_order(tr_pr, OxmlElement("w:cantSplit"), TR_PR_ORDER)
        if touched:
            lock_table_layout(tbl)

    cover_isolated = _isolate_cover(doc) if isolate_cover and (filled_cover or filled_sections) else False
    return {
        "filled_cover_fields": filled_cover,
        "unfilled_cover_fields": [k for k in values if k not in filled_cover],
        "filled_sections": filled_sections,
        "unmatched_sections": [k for k in sec_map if k not in filled_sections],
        "images_inserted": images,
        "cover_section_break_added": cover_isolated,
    }
