"""Read the structure of a ``.docx`` so an agent knows where and how to edit it.

Returns page setup, default fonts, a compact outline (headings, body paragraphs, tables
with cell previews) and — when present — template form slots (cover blanks and table
sections) usable by the ``fill_form`` edit operation. Indices match the editor locators.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from docx.oxml.ns import qn

from .blocks import StyleIndex
from .form import BLANK_CHARS, LABEL_RE, cover_paragraphs, normalize_key
from .ooxml import (
    W_DRAWING,
    W_P,
    W_PPR,
    W_RPR,
    W_SECTPR,
    W_TBL,
    W_TC,
    W_TR,
    iter_story_roots,
    open_document,
    paragraph_text,
    run_is_red,
)

_EMU_PER_CM = 360000.0


def _clip(text: str, limit: int) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _cm(length: Any) -> float | None:
    return round(int(length) / _EMU_PER_CM, 2) if length is not None else None


def _default_font(doc: Any) -> dict[str, Any]:
    out: dict[str, Any] = {}
    styles_el = doc.styles.element
    r_pr = styles_el.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{W_RPR}")
    normal = None
    for st in styles_el.findall(qn("w:style")):
        if st.get(qn("w:type")) == "paragraph" and st.get(qn("w:default")) in ("1", "true"):
            normal = st.find(W_RPR)
            break
    for src in (r_pr, normal):
        if src is None:
            continue
        fonts = src.find(qn("w:rFonts"))
        if fonts is not None:
            ea = fonts.get(qn("w:eastAsia")) or (
                f"theme:{fonts.get(qn('w:eastAsiaTheme'))}" if fonts.get(qn("w:eastAsiaTheme")) else None
            )
            la = fonts.get(qn("w:ascii")) or (
                f"theme:{fonts.get(qn('w:asciiTheme'))}" if fonts.get(qn("w:asciiTheme")) else None
            )
            if ea:
                out["east_asia"] = ea
            if la:
                out["latin"] = la
        sz = src.find(qn("w:sz"))
        if sz is not None and (sz.get(qn("w:val")) or "").isdigit():
            out["size_pt"] = int(sz.get(qn("w:val"))) / 2
    return out


def _cover_fields(doc: Any) -> list[dict[str, Any]]:
    fields: list[dict[str, Any]] = []
    for para in cover_paragraphs(doc):
        text = para.text
        if "：" not in text and ":" not in text:
            continue
        # Merge runs into (underlined?, text) segments, lifting colons trapped in underlines.
        segs: list[list[Any]] = []
        for run in para.runs:
            ul = bool(run.underline)
            if segs and segs[-1][0] == ul:
                segs[-1][1] += run.text or ""
            else:
                segs.append([ul, run.text or ""])
        for i in range(len(segs) - 1):
            if (
                not segs[i][0]
                and segs[i + 1][0]
                and segs[i + 1][1][:1] in ("：", ":")
                and segs[i][1].rstrip()
                and segs[i][1].rstrip()[-1] not in "：:"
            ):
                segs[i][1] += segs[i + 1][1][0]
                segs[i + 1][1] = segs[i + 1][1][1:]
        for i, (ul, seg) in enumerate(segs):
            if ul:
                continue
            matches = list(LABEL_RE.finditer(seg))
            for j, m in enumerate(matches):
                last = j == len(matches) - 1
                tail = seg[m.end():] if last else seg[m.end(): matches[j + 1].start()]
                if last and i + 1 < len(segs) and segs[i + 1][0] and tail.strip(BLANK_CHARS) == "":
                    value, underline = segs[i + 1][1], True
                else:
                    value, underline = tail, False
                fields.append({
                    "label": m.group(1).strip(),
                    "value": value.strip(BLANK_CHARS),
                    "underlined": underline,
                })
    return fields


def _table_sections(doc: Any) -> list[dict[str, Any]]:
    out = []
    for t_idx, tbl in enumerate(doc.element.body.findall(W_TBL)):
        for r_idx, tr in enumerate(tbl.findall(W_TR)):
            for c_idx, tc in enumerate(tr.findall(W_TC)):
                paras = tc.findall(W_P)
                if not paras:
                    continue
                heading = paragraph_text(paras[0]).strip()
                if not heading:
                    continue
                hints = [
                    paragraph_text(p).strip()
                    for p in paras
                    if any(run_is_red(r) for r in p.iter(qn("w:r")))
                ]
                if not (heading.endswith(("：", ":")) or hints):
                    continue
                body = [paragraph_text(p).strip() for p in paras[1:] if paragraph_text(p).strip()]
                out.append({
                    "table": t_idx,
                    "row": r_idx,
                    "col": c_idx,
                    "heading": normalize_key(heading),
                    "hint": _clip(" ".join(h for h in hints if h), 80) if hints else "",
                    "empty": not [b for b in body if b not in hints],
                })
    return out


def inspect_docx(docx_path: str | Path, *, max_items: int = 400, text_limit: int = 120) -> dict[str, Any]:
    """Summarize ``docx_path``: page setup, fonts, outline, headers/footers and form slots."""
    path = Path(docx_path).expanduser()
    doc = open_document(path)
    styles = StyleIndex(doc)
    body = doc.element.body

    sections = []
    for sec in doc.sections:
        sections.append({
            "page_cm": [_cm(sec.page_width), _cm(sec.page_height)],
            "orientation": "landscape" if (sec.page_width or 0) > (sec.page_height or 0) else "portrait",
            "margins_cm": {k: _cm(getattr(sec, f"{k}_margin")) for k in ("top", "bottom", "left", "right")},
        })

    outline: list[dict[str, Any]] = []
    p_idx = t_idx = 0
    truncated = False
    for child in body:
        if child.tag == W_P:
            text = paragraph_text(child).strip()
            images = sum(1 for _ in child.iter(W_DRAWING))
            brk = child.find(f"{W_PPR}/{W_SECTPR}") is not None
            if text or images or brk:
                if len(outline) < max_items:
                    item: dict[str, Any] = {"p": p_idx}
                    if text:
                        item["text"] = _clip(text, text_limit)
                    level = styles.heading_level(child)
                    if level is not None:
                        item["heading"] = level
                    name = styles.style_name(child)
                    if name and name != "Normal":
                        item["style"] = name
                    if images:
                        item["images"] = images
                    if child.find(f"{W_PPR}/{qn('w:numPr')}") is not None:
                        item["list"] = True
                    if brk:
                        item["section_break"] = True
                    outline.append(item)
                else:
                    truncated = True
            p_idx += 1
        elif child.tag == W_TBL:
            rows = child.findall(W_TR)
            if len(outline) < max_items:
                preview = [[_clip(paragraph_text(tc), 40) for tc in tr.findall(W_TC)] for tr in rows[:8]]
                item = {
                    "table": t_idx,
                    "rows": len(rows),
                    "cols": max((len(r) for r in preview), default=0),
                    "cells": preview,
                }
                if len(rows) > 8:
                    item["more_rows"] = len(rows) - 8
                outline.append(item)
            else:
                truncated = True
            t_idx += 1

    hf: list[str] = []
    for root in list(iter_story_roots(doc))[1:]:
        txt = " ".join(paragraph_text(p).strip() for p in root.iter(W_P)).strip()
        if txt and txt not in hf:
            hf.append(_clip(txt, text_limit))

    result: dict[str, Any] = {
        "file": str(path),
        "sections": sections,
        "default_font": _default_font(doc),
        "paragraphs": p_idx,
        "tables": t_idx,
        "outline": outline,
        "headers_footers": hf,
    }
    if truncated:
        result["truncated"] = True
    cover = _cover_fields(doc)
    table_sections = _table_sections(doc)
    if cover or table_sections:
        result["form"] = {"cover_fields": cover, "table_sections": table_sections}
    return result
