"""Low-level OOXML & WPS Office 12-point compatibility auditor."""

from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

from .sanitizer import (
    NS_MAP,
    get_tc_usable_width_emu,
    has_hard_page_break_before_first_table,
    is_red_color_hex,
)

_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _qn(prefix: str, local: str) -> str:
    return f"{{{NS_MAP[prefix]}}}{local}"


def _resolve_zip_target(rels_member: str, target: str) -> str:
    """Resolve an OOXML relationship Target path relative to its ``.rels`` owner."""
    if target.startswith("/"):
        return target.lstrip("/")
    rels_dir = posixpath.dirname(rels_member)
    # e.g. 'word/_rels' -> owner dir is 'word'; '_rels' -> ''
    if rels_dir.endswith("/_rels"):
        owner_dir = rels_dir[: -len("/_rels")]
    elif rels_dir == "_rels":
        owner_dir = ""
    else:
        owner_dir = rels_dir
    joined = posixpath.join(owner_dir, target) if owner_dir else target
    return posixpath.normpath(joined)


def _safe_int(val: str | None) -> int | None:
    if val is None:
        return None
    try:
        return int(val)
    except (TypeError, ValueError):
        return None


def _get_page_usable_width_emu(doc_xml: Any) -> int:
    sect_pr = doc_xml.find(".//w:sectPr", NS_MAP)
    pg_w = 11906  # A4 default in dxa (21.0 cm)
    left_mar = 1800
    right_mar = 1800
    if sect_pr is not None:
        pg_sz = sect_pr.find("w:pgSz", NS_MAP)
        if pg_sz is not None:
            w = _safe_int(pg_sz.get(_qn("w", "w")))
            if w is not None and w > 0:
                pg_w = w
        pg_mar = sect_pr.find("w:pgMar", NS_MAP)
        if pg_mar is not None:
            lm = _safe_int(pg_mar.get(_qn("w", "left")))
            rm = _safe_int(pg_mar.get(_qn("w", "right")))
            if lm is not None and lm >= 0:
                left_mar = lm
            if rm is not None and rm >= 0:
                right_mar = rm
    return max(1000, pg_w - left_mar - right_mar) * 635


def _find_enclosing_tc_and_tbl(el: Any) -> tuple[Any | None, Any | None]:
    tc_tag = _qn("w", "tc")
    tbl_tag = _qn("w", "tbl")
    tc_el = None
    tbl_el = None
    curr = el.getparent()
    while curr is not None:
        if tc_el is None and curr.tag == tc_tag:
            tc_el = curr
        elif tc_el is not None and curr.tag == tbl_tag:
            tbl_el = curr
            break
        curr = curr.getparent()
    return tc_el, tbl_el


def _is_non_empty_text_run(r_el: Any) -> bool:
    for t_el in r_el.findall("w:t", NS_MAP):
        if t_el.text and t_el.text.strip():
            return True
    return False


def _make_failure_report(file_str: str, reason: str) -> dict[str, Any]:
    check_names = (
        "xml_and_media_integrity",
        "wps_ul_trail_space",
        "cover_page_break",
        "table_fixed_layout",
        "exact_row_height",
        "inline_images_only",
        "image_width_fit",
        "unique_drawing_ids",
        "east_asia_font_coverage",
        "no_residual_red_hints",
        "header_footer_integrity",
        "table_borders",
    )
    checks: dict[str, dict[str, Any]] = {}
    for idx, name in enumerate(check_names):
        checks[name] = {
            "passed": False,
            "detail": reason if idx == 0 else "Skipped due to invalid DOCX archive/XML",
        }
    return {
        "file": file_str,
        "passed": False,
        "pass_count": 0,
        "total_checks": len(checks),
        "checks": checks,
        "issues": [f"{k}: {v['detail']}" for k, v in checks.items()],
    }


def audit_docx(docx_path: str | Path) -> dict[str, Any]:
    """Unpack a ``.docx`` ZIP archive and audit 12 OOXML & WPS Office compatibility checks.

    Checks performed:
      1. ``xml_and_media_integrity`` — XML well-formedness & no dangling media/rel rIds
      2. ``wps_ul_trail_space`` — ``w:compat/w:ulTrailSpace`` present in ``settings.xml``
      3. ``cover_page_break`` — hard page break isolating cover from first table
      4. ``table_fixed_layout`` — ``w:tblLayout="fixed"`` in schema order & ``tblGrid``/``tcW`` sync
      5. ``exact_row_height`` — no ``hRule="exact"`` clipping trap on long/content cells
      6. ``inline_images_only`` — zero floating ``wp:anchor`` images (all ``wp:inline``)
      7. ``image_width_fit`` — every inline image width fits within its container usable width
      8. ``unique_drawing_ids`` — globally unique ``wp:docPr`` & ``pic:cNvPr`` IDs
      9. ``east_asia_font_coverage`` — explicit ``w:eastAsia`` on >=95% of non-empty text runs
     10. ``no_residual_red_hints`` — zero leftover red instructional prompt hints
     11. ``header_footer_integrity`` — valid header/footer parts and metadata summary
     12. ``table_borders`` — valid table border definitions and outer/inner width summary

    Returns:
        ``{"file": str, "passed": bool, "pass_count": int, "total_checks": int,
        "checks": dict, "issues": list[str]}``.
    """
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"DOCX file not found: {path}")

    file_str = str(path)
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        return _make_failure_report(file_str, f"Invalid ZIP archive: {exc}")

    checks: dict[str, dict[str, Any]] = {}

    with zf as z:
        names = set(z.namelist())
        if "word/document.xml" not in names:
            return _make_failure_report(file_str, "Missing required entry 'word/document.xml'")

        # ------------------------------------------------------------------
        # 1. XML well-formedness & dangling media / relationship rIds
        # ------------------------------------------------------------------
        xml_parser = etree.XMLParser(resolve_entities=False, no_network=True)
        xml_errors: list[str] = []
        parsed_parts: dict[str, Any] = {}
        for member in sorted(names):
            if member.endswith((".xml", ".rels")):
                try:
                    parsed_parts[member] = etree.fromstring(z.read(member), parser=xml_parser)
                except etree.XMLSyntaxError as exc:
                    xml_errors.append(f"{member}: {exc}")

        if "word/document.xml" not in parsed_parts:
            return _make_failure_report(
                file_str,
                f"Malformed word/document.xml: {'; '.join(xml_errors)}",
            )

        doc_xml = parsed_parts["word/document.xml"]
        settings_xml = parsed_parts.get("word/settings.xml")
        body_el = doc_xml.find("w:body", NS_MAP)
        if body_el is None:
            return _make_failure_report(file_str, "Missing <w:body> inside word/document.xml")

        # Validate all internal relationships in *.rels files
        dangling_rels: list[str] = []
        doc_rels_map: dict[str, tuple[str, str]] = {}  # rId -> (resolved_target, mode)
        rel_tag = f"{{{_RELS_NS}}}Relationship"

        for member, rels_root in parsed_parts.items():
            if not member.endswith(".rels"):
                continue
            for rel in rels_root.findall(rel_tag):
                rid = rel.get("Id") or ""
                target = rel.get("Target") or ""
                mode = (rel.get("TargetMode") or "Internal").strip()
                if mode.lower() == "external":
                    if member == "word/_rels/document.xml.rels" and rid:
                        doc_rels_map[rid] = (target, "External")
                    continue
                resolved = _resolve_zip_target(member, target)
                if member == "word/_rels/document.xml.rels" and rid:
                    doc_rels_map[rid] = (resolved, "Internal")
                if resolved not in names:
                    dangling_rels.append(f"{member}:{rid} -> {resolved}")

        # Verify every <a:blip r:embed="..."> in document.xml resolves to an existing ZIP entry
        for blip in doc_xml.findall(".//a:blip", NS_MAP):
            embed_rid = blip.get(_qn("r", "embed"))
            if embed_rid:
                if embed_rid not in doc_rels_map:
                    dangling_rels.append(f"document.xml blip r:embed={embed_rid} missing in rels")
                else:
                    target_path, mode = doc_rels_map[embed_rid]
                    if mode == "Internal" and target_path not in names:
                        dangling_rels.append(f"document.xml blip {embed_rid} -> {target_path} missing")

        integrity_ok = not xml_errors and not dangling_rels
        if integrity_ok:
            integrity_detail = f"All {len(parsed_parts)} XML/rels parts valid, 0 dangling media rIds"
        else:
            parts_err = xml_errors + dangling_rels
            integrity_detail = f"Errors ({len(parts_err)}): " + "; ".join(parts_err[:5])
        checks["xml_and_media_integrity"] = {
            "passed": integrity_ok,
            "detail": integrity_detail,
        }

        # ------------------------------------------------------------------
        # 2. WPS w:ulTrailSpace setting
        # ------------------------------------------------------------------
        has_ul_trail = (
            settings_xml is not None
            and settings_xml.find(".//w:ulTrailSpace", NS_MAP) is not None
        )
        checks["wps_ul_trail_space"] = {
            "passed": has_ul_trail,
            "detail": (
                "w:compat/w:ulTrailSpace enabled"
                if has_ul_trail
                else "Missing w:ulTrailSpace in word/settings.xml"
            ),
        }

        # ------------------------------------------------------------------
        # 3. Hard page break isolating cover from first table
        # ------------------------------------------------------------------
        has_cover, has_break = has_hard_page_break_before_first_table(body_el)
        if not has_cover:
            checks["cover_page_break"] = {
                "passed": True,
                "detail": "No cover page before first table (N/A)",
            }
        elif has_break:
            checks["cover_page_break"] = {
                "passed": True,
                "detail": "Hard page break isolates cover from first table",
            }
        else:
            checks["cover_page_break"] = {
                "passed": False,
                "detail": "Missing hard page break between cover and first table",
            }

        # ------------------------------------------------------------------
        # 4. Table fixed layout (schema order) & tblGrid/tcW consistency
        # ------------------------------------------------------------------
        tables = body_el.findall(".//w:tbl", NS_MAP)
        layout_issues: list[str] = []
        for t_idx, tbl in enumerate(tables):
            tbl_pr = tbl.find("w:tblPr", NS_MAP)
            tbl_layout = tbl_pr.find("w:tblLayout", NS_MAP) if tbl_pr is not None else None
            if tbl_layout is None or tbl_layout.get(_qn("w", "type")) != "fixed":
                layout_issues.append(f"Table {t_idx}: missing w:tblLayout='fixed'")
            elif tbl_pr is not None:
                children_tags = [child.tag for child in tbl_pr]
                layout_pos = children_tags.index(tbl_layout.tag)
                for later_local in ("tblCellMar", "tblLook"):
                    later_tag = _qn("w", later_local)
                    if later_tag in children_tags and layout_pos > children_tags.index(later_tag):
                        layout_issues.append(
                            f"Table {t_idx}: w:tblLayout placed after w:{later_local}"
                        )

            # Check tblGrid / tcW consistency respecting gridBefore and gridSpan
            grid_widths = [
                w
                for gc in tbl.findall("w:tblGrid/w:gridCol", NS_MAP)
                if (w := _safe_int(gc.get(_qn("w", "w")))) is not None and w > 0
            ]
            if grid_widths:
                for r_idx, tr in enumerate(tbl.findall("w:tr", NS_MAP)):
                    col_cursor = 0
                    tr_pr = tr.find("w:trPr", NS_MAP)
                    if tr_pr is not None:
                        gb = tr_pr.find("w:gridBefore", NS_MAP)
                        if gb is not None:
                            gb_val = _safe_int(gb.get(_qn("w", "val")))
                            if gb_val is not None and gb_val > 0:
                                col_cursor += gb_val
                    tcs = tr.findall("w:tc", NS_MAP)
                    spans: list[tuple[Any, int]] = []
                    for tc in tcs:
                        tc_pr = tc.find("w:tcPr", NS_MAP)
                        span = 1
                        if tc_pr is not None:
                            gs = tc_pr.find("w:gridSpan", NS_MAP)
                            if gs is not None:
                                gs_val = _safe_int(gs.get(_qn("w", "val")))
                                if gs_val is not None and gs_val > 0:
                                    span = gs_val
                        spans.append((tc, span))

                    if col_cursor + sum(s for _, s in spans) == len(grid_widths):
                        pos = col_cursor
                        for tc, span in spans:
                            expected_w = sum(grid_widths[pos : pos + span])
                            pos += span
                            tc_pr = tc.find("w:tcPr", NS_MAP)
                            tc_w = tc_pr.find("w:tcW", NS_MAP) if tc_pr is not None else None
                            if tc_w is not None and tc_w.get(_qn("w", "type")) in (None, "dxa"):
                                actual_w = _safe_int(tc_w.get(_qn("w", "w")))
                                if actual_w is not None and abs(actual_w - expected_w) > 20:
                                    layout_issues.append(
                                        f"Table {t_idx} Row {r_idx}: tcW={actual_w} != grid={expected_w}"
                                    )

        if not tables:
            checks["table_fixed_layout"] = {
                "passed": True,
                "detail": "No tables in document (N/A)",
            }
        elif not layout_issues:
            checks["table_fixed_layout"] = {
                "passed": True,
                "detail": f"All {len(tables)} table(s) use fixed layout with synced tblGrid/tcW",
            }
        else:
            checks["table_fixed_layout"] = {
                "passed": False,
                "detail": "; ".join(layout_issues[:5]),
            }

        # ------------------------------------------------------------------
        # 5. Exact row height clipping check on content / long cells
        # ------------------------------------------------------------------
        clipped_rows: list[str] = []
        for t_idx, tbl in enumerate(tables):
            for r_idx, tr in enumerate(tbl.findall("w:tr", NS_MAP)):
                tr_h = tr.find("w:trPr/w:trHeight", NS_MAP)
                if tr_h is None or tr_h.get(_qn("w", "hRule")) != "exact":
                    continue
                paras = tr.findall(".//w:tc/w:p", NS_MAP)
                row_text = "".join(tr.itertext()).strip()
                has_drawing = bool(tr.findall(".//w:drawing", NS_MAP))
                has_red = any(
                    is_red_color_hex(c.get(_qn("w", "val")))
                    for c in tr.findall(".//w:rPr/w:color", NS_MAP)
                )
                if len(paras) >= 2 or len(row_text) > 60 or has_drawing or has_red:
                    clipped_rows.append(f"T{t_idx}R{r_idx}")

        checks["exact_row_height"] = {
            "passed": not clipped_rows,
            "detail": (
                "No hRule='exact' clipping traps on content rows"
                if not clipped_rows
                else f"hRule='exact' may clip content on rows: {', '.join(clipped_rows)}"
            ),
        }

        # ------------------------------------------------------------------
        # 6. Inline vs anchor images
        # ------------------------------------------------------------------
        inlines = doc_xml.findall(".//wp:inline", NS_MAP)
        anchors = doc_xml.findall(".//wp:anchor", NS_MAP)
        checks["inline_images_only"] = {
            "passed": len(anchors) == 0,
            "detail": (
                f"inline={len(inlines)}, anchor=0"
                if len(anchors) == 0
                else f"Found {len(anchors)} floating wp:anchor image(s) (WPS drift risk)"
            ),
        }

        # ------------------------------------------------------------------
        # 7. Image width <= container usable width
        # ------------------------------------------------------------------
        page_usable_emu = _get_page_usable_width_emu(doc_xml)
        overflows: list[str] = []
        widths_cm: list[float] = []
        for idx_img, inl in enumerate(inlines):
            ext = inl.find("wp:extent", NS_MAP)
            if ext is None:
                continue
            cx = _safe_int(ext.get("cx"))
            if cx is None:
                continue
            widths_cm.append(round(cx / 360000.0, 2))
            tc_el, tbl_el = _find_enclosing_tc_and_tbl(inl)
            if tc_el is not None and tbl_el is not None:
                max_emu = get_tc_usable_width_emu(tbl_el, tc_el)
            else:
                max_emu = page_usable_emu
            if cx > max_emu + 100:
                overflows.append(
                    f"img#{idx_img + 1}({cx / 360000.0:.2f}cm > {max_emu / 360000.0:.2f}cm)"
                )

        checks["image_width_fit"] = {
            "passed": not overflows,
            "detail": (
                f"All {len(widths_cm)} inline image(s) fit container (widths_cm={widths_cm})"
                if not overflows
                else f"Image overflow detected: {', '.join(overflows)}"
            ),
        }

        # ------------------------------------------------------------------
        # 8. Globally unique wp:docPr & pic:cNvPr IDs
        # ------------------------------------------------------------------
        all_drawing_ids: list[str] = []
        invalid_ids: list[str] = []
        story_parts = [doc_xml] + [
            xml
            for name, xml in parsed_parts.items()
            if (name.startswith("word/header") or name.startswith("word/footer"))
            and name.endswith(".xml")
        ]
        for part_xml in story_parts:
            for tag in (".//wp:docPr", ".//pic:cNvPr"):
                for node in part_xml.findall(tag, NS_MAP):
                    node_id = node.get("id")
                    if node_id is None or not node_id.isdigit():
                        invalid_ids.append(str(node_id))
                    else:
                        all_drawing_ids.append(node_id)

        unique_ok = not invalid_ids and len(all_drawing_ids) == len(set(all_drawing_ids))
        checks["unique_drawing_ids"] = {
            "passed": unique_ok,
            "detail": (
                f"All {len(all_drawing_ids)} drawing IDs are unique"
                if unique_ok
                else f"Duplicate or invalid drawing IDs: ids={all_drawing_ids}, invalid={invalid_ids}"
            ),
        }

        # ------------------------------------------------------------------
        # 9. w:eastAsia font coverage on non-empty text runs
        # ------------------------------------------------------------------
        non_empty_runs = [
            r for r in doc_xml.findall(".//w:r", NS_MAP) if _is_non_empty_text_run(r)
        ]
        with_ea = 0
        for r in non_empty_runs:
            r_fonts = r.find("w:rPr/w:rFonts", NS_MAP)
            if r_fonts is not None and r_fonts.get(_qn("w", "eastAsia")):
                with_ea += 1
        total_runs = len(non_empty_runs)
        coverage_pct = 100.0 if total_runs == 0 else round(100.0 * with_ea / total_runs, 1)
        ea_ok = coverage_pct >= 95.0
        checks["east_asia_font_coverage"] = {
            "passed": ea_ok,
            "detail": f"{with_ea}/{total_runs} non-empty runs have explicit w:eastAsia ({coverage_pct}%)",
        }

        # ------------------------------------------------------------------
        # 10. Residual red instructional prompt hints
        # ------------------------------------------------------------------
        red_hints: list[str] = []
        for p in doc_xml.findall(".//w:p", NS_MAP):
            for r in p.findall("w:r", NS_MAP):
                col = r.find("w:rPr/w:color", NS_MAP)
                if col is not None and is_red_color_hex(col.get(_qn("w", "val"))):
                    snippet = "".join(p.itertext()).strip()
                    if snippet:
                        red_hints.append(snippet[:24])
                    break
        checks["no_residual_red_hints"] = {
            "passed": len(red_hints) == 0,
            "detail": (
                "0 residual red prompt hints"
                if not red_hints
                else f"Found {len(red_hints)} residual red hint(s): {red_hints[:5]}"
            ),
        }

        # ------------------------------------------------------------------
        # 11. Header / footer integrity
        # ------------------------------------------------------------------
        hf_broken: list[str] = []
        has_header_text = False
        has_page_field = False
        for ref_tag in (".//w:headerReference", ".//w:footerReference"):
            for ref in doc_xml.findall(ref_tag, NS_MAP):
                rid = ref.get(_qn("r", "id"))
                if not rid or rid not in doc_rels_map:
                    hf_broken.append(f"Missing rel for {ref.tag} r:id={rid}")
                    continue
                target_part, _ = doc_rels_map[rid]
                if target_part not in parsed_parts:
                    hf_broken.append(f"Missing or invalid XML part {target_part}")
                    continue
                part_xml = parsed_parts[target_part]
                if "header" in ref_tag and "".join(part_xml.itertext()).strip():
                    has_header_text = True
                if "footer" in ref_tag and (
                    part_xml.findall(".//w:fldSimple", NS_MAP)
                    or part_xml.findall(".//w:instrText", NS_MAP)
                ):
                    has_page_field = True

        sect_pr = doc_xml.find(".//w:sectPr", NS_MAP)
        has_diff_first = sect_pr is not None and sect_pr.find("w:titlePg", NS_MAP) is not None
        checks["header_footer_integrity"] = {
            "passed": not hf_broken,
            "detail": (
                f"Header={has_header_text}, PageNum={has_page_field}, DiffFirstPage={has_diff_first}"
                if not hf_broken
                else "; ".join(hf_broken[:5])
            ),
        }

        # ------------------------------------------------------------------
        # 12. Table borders integrity & summary
        # ------------------------------------------------------------------
        border_summaries: list[str] = []
        border_errors: list[str] = []
        for t_idx, tbl in enumerate(tables):
            tbl_pr = tbl.find("w:tblPr", NS_MAP)
            borders = tbl_pr.find("w:tblBorders", NS_MAP) if tbl_pr is not None else None
            if borders is not None:
                for side in borders:
                    val = side.get(_qn("w", "val"))
                    if val is None or not val.strip():
                        border_errors.append(f"Table {t_idx}: empty w:val on {side.tag}")
                top_el = borders.find("w:top", NS_MAP)
                inh_el = borders.find("w:insideH", NS_MAP)
                top_sz = top_el.get(_qn("w", "sz")) if top_el is not None else "none"
                inh_sz = inh_el.get(_qn("w", "sz")) if inh_el is not None else "none"
                border_summaries.append(f"T{t_idx}(outer={top_sz},inner={inh_sz})")
            else:
                tbl_style = tbl_pr.find("w:tblStyle", NS_MAP) if tbl_pr is not None else None
                if tbl_style is not None and tbl_style.get(_qn("w", "val")):
                    border_summaries.append(
                        f"T{t_idx}(style={tbl_style.get(_qn('w', 'val'))})"
                    )
                else:
                    border_summaries.append(f"T{t_idx}(default)")

        checks["table_borders"] = {
            "passed": not border_errors,
            "detail": (
                ("No tables (N/A)" if not tables else ", ".join(border_summaries))
                if not border_errors
                else "; ".join(border_errors[:5])
            ),
        }

    pass_count = sum(1 for item in checks.values() if item["passed"])
    total_checks = len(checks)
    issues = [f"{name}: {item['detail']}" for name, item in checks.items() if not item["passed"]]

    return {
        "file": file_str,
        "passed": pass_count == total_checks,
        "pass_count": pass_count,
        "total_checks": total_checks,
        "checks": checks,
        "issues": issues,
    }
