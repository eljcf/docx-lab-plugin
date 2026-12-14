"""fill_form (and fill_docx_inplace) on synthetic, edge-case and shipped example templates."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

from docx_lab_plugin import edit_docx, fill_docx_inplace, inspect_docx
from docx_lab_plugin.form import _cover_has_break

from .conftest import EXAMPLE_DIR, EXAMPLE_TEMPLATE, NS, _set_run_font, make_png, read_part

W = "{%s}" % NS["w"]


def wv(el, attr: str = "val"):
    return el.get(f"{W}{attr}")


def text(el) -> str:
    return "".join(t.text or "" for t in el.iter(f"{W}t"))


def body(path: Path):
    return read_part(path, "word/document.xml").find(f"{W}body")


def first_table(path: Path):
    return body(path).find(f"{W}tbl")


def cover_paras(path: Path):
    out = []
    for c in body(path):
        if c.tag == f"{W}tbl":
            break
        if c.tag == f"{W}p":
            out.append(c)
    return out


def cover_para(path: Path, needle: str):
    return next(p for p in cover_paras(path) if needle in text(p))


def underlined(r) -> bool:
    u = r.find(f"{W}rPr/{W}u")
    return u is not None and wv(u) not in (None, "none")


def underlined_texts(p) -> list[str]:
    return [text(r).strip() for r in p.findall(f"{W}r") if underlined(r) and text(r).strip()]


def is_red(r) -> bool:
    col = r.find(f"{W}rPr/{W}color")
    if col is None or not wv(col) or len(wv(col)) != 6:
        return False
    v = wv(col)
    return int(v[0:2], 16) >= 180 and int(v[2:4], 16) <= 70 and int(v[4:6], 16) <= 70


def cell(path: Path, row: int, col: int = 0):
    return first_table(path).findall(f"{W}tr")[row].findall(f"{W}tc")[col]


COVER = {
    "专业": "网络空间安全",
    "报告人": "张三",
    "学号": "2026150042",
    "班级": "网安2班",
    "实验时间": "2026年5月10日",
    "不存在的字段": "x",
}


@pytest.fixture
def filled_synthetic(synthetic_template: Path, sample_png: Path):
    out = synthetic_template.with_name("synthetic_filled.docx")
    result = edit_docx(
        synthetic_template,
        [{
            "op": "fill_form",
            "cover_fields": COVER,
            "sections": {
                "实验步骤与结果": [
                    {"type": "subheading", "text": "1. 配置规则"},
                    {"type": "paragraph", "text": "执行如下命令："},
                    {"type": "code", "text": "iptables -A INPUT -p tcp --dport 21 -j DROP"},
                    {"type": "image", "path": str(sample_png), "caption": "图 1  拦截结果"},
                ],
                "实验结论：": ["本次实验完成了 **防火墙** 配置。"],
                "不存在的章节": ["x"],
            },
        }],
        out,
    )
    return out, result["results"][0]


# --------------------------------------------------------------------------------------
# synthetic template
# --------------------------------------------------------------------------------------


def test_synthetic_summary(filled_synthetic):
    _, res = filled_synthetic
    assert res["op"] == "fill_form"
    assert res["filled_cover_fields"] == ["专业", "报告人", "学号", "班级", "实验时间"]
    assert res["unfilled_cover_fields"] == ["不存在的字段"]
    assert res["filled_sections"] == ["实验步骤与结果", "实验结论"]
    assert res["unmatched_sections"] == ["不存在的章节"]
    assert res["images_inserted"] == 1
    assert res["cover_section_break_added"] is True


def test_fragmented_label_filled(filled_synthetic):
    out, _ = filled_synthetic
    p = cover_para(out, "网络空间安全")
    runs = p.findall(f"{W}r")
    assert [text(r) for r in runs][:2] == ["专", "业："]
    assert underlined_texts(p) == ["网络空间安全"]
    value_run = next(r for r in runs if "网络空间安全" in text(r))
    assert text(value_run).startswith("  ") and text(value_run).endswith("  ")
    fonts = value_run.find(f"{W}rPr/{W}rFonts")
    assert wv(fonts, "eastAsia") == "黑体"


def test_multi_slot_line(filled_synthetic):
    out, _ = filled_synthetic
    p = cover_para(out, "报告人")
    assert underlined_texts(p) == ["张三", "2026150042", "网安2班"]
    t = text(p)
    assert t.index("报告人：") < t.index("张三") < t.index("学号：") < t.index("2026150042") < t.index("班级：")


def test_label_without_underline_gets_value_run(filled_synthetic):
    out, _ = filled_synthetic
    p = cover_para(out, "实验时间")
    assert underlined_texts(p) == ["2026年5月10日"]
    assert text(p.findall(f"{W}r")[0]) == "实验时间："


def test_prefilled_and_url_paragraphs_untouched(filled_synthetic, synthetic_template):
    out, _ = filled_synthetic
    assert text(cover_para(out, "课程名称")) == text(cover_para(synthetic_template, "课程名称"))
    assert text(cover_para(out, "参考链接")) == "参考链接 http://192.168.10.10:8080 截止 10:30"


def test_sections_replace_red_hints(filled_synthetic):
    out, _ = filled_synthetic
    steps = cell(out, 1)
    paras = steps.findall(f"{W}p")
    assert text(paras[0]) == "实验步骤与结果："
    assert paras[0].find(f"{W}pPr/{W}keepNext") is not None
    assert not any(is_red(r) for r in steps.iter(f"{W}r"))
    assert "请逐条记录" not in text(steps)
    assert "iptables -A INPUT" in text(steps)
    assert steps.find(f".//{W}drawing") is not None
    conclusion = cell(out, 2)
    assert not any(is_red(r) for r in conclusion.iter(f"{W}r"))
    assert "防火墙" in text(conclusion)
    # body text copies the template's reference body paragraph (实验原理): 宋体 10.5pt + indent
    body_p = next(p for p in conclusion.findall(f"{W}p") if "本次实验" in text(p))
    r_pr = body_p.find(f"{W}r/{W}rPr")
    assert wv(r_pr.find(f"{W}sz")) == "21"
    assert wv(r_pr.find(f"{W}rFonts"), "eastAsia") == "宋体"
    assert body_p.find(f"{W}pPr/{W}ind") is not None
    # unfilled section stays as is
    assert text(cell(out, 3)) == "思考题解答："


def test_image_fits_cell(filled_synthetic):
    out, _ = filled_synthetic
    steps = cell(out, 1)
    cx = int(next(steps.iter("{%s}extent" % NS["wp"])).get("cx"))
    assert cx <= (8300 - 160 - 160) * 635


def test_row_heights_and_keep_together(filled_synthetic):
    out, _ = filled_synthetic
    rows = first_table(out).findall(f"{W}tr")
    assert wv(rows[1].find(f"{W}trPr/{W}trHeight"), "hRule") == "atLeast"
    assert rows[1].find(f"{W}trPr/{W}cantSplit") is None
    assert rows[4].find(f"{W}trPr/{W}cantSplit") is not None  # 指导教师批阅意见
    assert all(r.find(f"{W}trPr/{W}cantSplit") is None for r in rows[:4])
    assert wv(first_table(out).find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"


def test_cover_section_break(filled_synthetic):
    out, _ = filled_synthetic
    b = body(out)
    children = list(b)
    first_tbl = next(i for i, c in enumerate(children) if c.tag == f"{W}tbl")
    breakers = [c for c in children[:first_tbl] if c.find(f"{W}pPr/{W}sectPr") is not None]
    assert len(breakers) == 1
    cover_sect = breakers[0].find(f"{W}pPr/{W}sectPr")
    assert wv(cover_sect.find(f"{W}type")) == "nextPage"
    assert b.find(f"{W}sectPr/{W}titlePg") is None  # first-page header moves to the cover section
    assert len(Document(str(out)).sections) == 2


def test_ul_trail_space_before_compat_setting(filled_synthetic):
    out, _ = filled_synthetic
    compat = read_part(out, "word/settings.xml").find(f"{W}compat")
    tags = [c.tag for c in compat]
    assert f"{W}ulTrailSpace" in tags
    assert f"{W}compatSetting" in tags
    first_setting = tags.index(f"{W}compatSetting")
    assert tags.index(f"{W}ulTrailSpace") < first_setting
    assert all(t == f"{W}compatSetting" for t in tags[first_setting:])


def test_refill_overwrites_previous_values(filled_synthetic):
    out, _ = filled_synthetic
    again = out.with_name("synthetic_refilled.docx")
    res = edit_docx(out, [{"op": "fill_form", "cover_fields": {"报告人": "李四", "专业": "软件工程"}}], again)
    assert res["results"][0]["filled_cover_fields"] == ["专业", "报告人"]
    p = cover_para(again, "报告人")
    assert underlined_texts(p) == ["李四", "2026150042", "网安2班"]
    assert underlined_texts(cover_para(again, "软件工程")) == ["软件工程"]
    assert res["results"][0]["cover_section_break_added"] is False  # break already there


def test_isolate_cover_can_be_disabled(synthetic_template):
    out = synthetic_template.with_name("no_isolation.docx")
    res = edit_docx(synthetic_template, [{"op": "fill_form", "cover_fields": {"专业": "x"}, "isolate_cover": False}], out)
    assert res["results"][0]["cover_section_break_added"] is False
    assert not [p for p in body(out).iter(f"{W}p") if p.find(f"{W}pPr/{W}sectPr") is not None]


def test_existing_page_break_prevents_extra_section(synthetic_template):
    with_break = synthetic_template.with_name("with_break.docx")
    edit_docx(synthetic_template, [{"op": "insert", "before": {"table_index": 0}, "blocks": [{"type": "page_break"}]}], with_break)
    out = synthetic_template.with_name("with_break_filled.docx")
    res = edit_docx(with_break, [{"op": "fill_form", "cover_fields": {"专业": "x"}}], out)
    assert res["results"][0]["cover_section_break_added"] is False
    assert _cover_has_break(Document(str(out)).element.body) == (True, True)


def test_custom_keep_together_headings(synthetic_template):
    out = synthetic_template.with_name("keep.docx")
    edit_docx(
        synthetic_template,
        [{"op": "fill_form", "sections": {"实验结论": ["x"]}, "keep_together_headings": ["思考题"]}],
        out,
    )
    rows = first_table(out).findall(f"{W}tr")
    assert rows[3].find(f"{W}trPr/{W}cantSplit") is not None
    assert rows[4].find(f"{W}trPr/{W}cantSplit") is None


def test_colon_trapped_inside_underline(tmp_path):
    from docx import Document as NewDoc

    doc = NewDoc()
    p = doc.add_paragraph()
    _set_run_font(p.add_run("学院"), ea="黑体", size_pt=14, bold=True)
    _set_run_font(p.add_run("：          "), ea="黑体", size_pt=14, underline=True)
    doc.add_table(rows=1, cols=1).rows[0].cells[0].paragraphs[0].add_run("实验内容：")
    src = tmp_path / "trapped.docx"
    doc.save(str(src))
    info = inspect_docx(src)
    assert {"label": "学院", "value": "", "underlined": True} in info["form"]["cover_fields"]

    out = tmp_path / "trapped_out.docx"
    res = edit_docx(src, [{"op": "fill_form", "cover_fields": {"学院": "计算机学院"}}], out)
    assert res["results"][0]["filled_cover_fields"] == ["学院"]
    runs = cover_paras(out)[0].findall(f"{W}r")
    assert text(runs[0]) == "学院："
    assert underlined(runs[1]) and text(runs[1]).strip() == "计算机学院"
    assert "：" not in text(runs[1])


def test_paragraph_with_inline_image_is_not_destroyed(tmp_path, sample_png):
    from docx import Document as NewDoc

    doc = NewDoc()
    p = doc.add_paragraph()
    _set_run_font(p.add_run("姓名："), ea="黑体", size_pt=14)
    p.add_run().add_picture(str(sample_png))
    doc.add_table(rows=1, cols=1).rows[0].cells[0].paragraphs[0].add_run("实验内容：")
    src = tmp_path / "with_image.docx"
    doc.save(str(src))

    out = tmp_path / "with_image_out.docx"
    res = edit_docx(src, [{"op": "fill_form", "cover_fields": {"姓名": "张三"}}], out)
    r = res["results"][0]
    assert r["filled_cover_fields"] == []
    assert r["unfilled_cover_fields"] == ["姓名"]
    p_out = cover_paras(out)[0]
    assert p_out.find(f".//{W}drawing") is not None, "inline image must survive"
    assert text(p_out) == "姓名："


# --------------------------------------------------------------------------------------
# edge-case template
# --------------------------------------------------------------------------------------


@pytest.fixture
def filled_edge(edge_case_template: Path, wide_png: Path):
    out = edge_case_template.with_name("edge_filled.docx")
    res = edit_docx(
        edge_case_template,
        [{
            "op": "fill_form",
            "cover_fields": {"姓名": "王五", "学号": "2026001", "学院": "软件学院", "指导教师": "李老师"},
            "sections": {
                "实验过程记录": [
                    {"type": "paragraph", "text": "过程描述"},
                    {"type": "bullet_list", "items": ["要点一", "要点二"]},
                    {"type": "image", "path": str(wide_png)},
                    {"type": "table", "rows": [["参数", "值"], ["a", "1"]]},
                ],
            },
        }],
        out,
    )
    return out, res["results"][0]


def test_edge_summary(filled_edge):
    _, r = filled_edge
    assert r["filled_cover_fields"] == ["姓名", "学号", "学院", "指导教师"]
    assert r["unfilled_cover_fields"] == []
    assert r["filled_sections"] == ["实验过程记录"]
    assert r["images_inserted"] == 1


def test_edge_no_underline_multi_slot_rebuilt(filled_edge):
    out, _ = filled_edge
    p = cover_paras(out)[0]
    assert underlined_texts(p) == ["王五", "2026001"]
    assert text(p).replace(" ", "") == "姓名：王五学号：2026001"
    for r in p.findall(f"{W}r"):
        assert wv(r.find(f"{W}rPr/{W}rFonts"), "eastAsia") == "黑体"


def test_edge_trailing_label_appends_value(filled_edge):
    out, _ = filled_edge
    p = cover_paras(out)[1]
    assert underlined_texts(p) == ["软件学院", "李老师"]
    assert text(p).index("指导教师：") < text(p).index("李老师")


def test_edge_merged_cell_section(filled_edge):
    out, _ = filled_edge
    tbl = first_table(out)
    rows = tbl.findall(f"{W}tr")
    merged = rows[0].findall(f"{W}tc")[1]
    assert wv(merged.find(f"{W}tcPr/{W}gridSpan")) == "2"
    # stale oversized tcW (9500) is synced to the grid span (3000 + 3000)
    assert wv(merged.find(f"{W}tcPr/{W}tcW"), "w") == "6000"
    assert not any(is_red(r) for r in merged.iter(f"{W}r"))
    blocks = [c for c in merged if c.tag in (f"{W}p", f"{W}tbl")]
    assert blocks[-1].tag == f"{W}p"
    nested = merged.find(f"{W}tbl")
    assert int(wv(nested.find(f"{W}tblPr/{W}tblW"), "w")) <= 6000
    cx = int(next(merged.iter("{%s}extent" % NS["wp"])).get("cx"))
    assert cx <= (6000 - 320) * 635
    # body text style: copied from the non-red 注意事项 paragraph (宋体 10.5pt)
    body_p = next(p for p in merged.findall(f"{W}p") if text(p) == "过程描述")
    r_pr = body_p.find(f"{W}r/{W}rPr")
    assert wv(r_pr.find(f"{W}sz")) == "21"
    assert wv(r_pr.find(f"{W}rFonts"), "eastAsia") == "宋体"
    list_p = next(p for p in merged.findall(f"{W}p") if text(p) == "要点一")
    assert list_p.find(f"{W}pPr/{W}numPr") is not None
    assert wv(tbl.find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"
    assert rows[3].find(f"{W}trPr/{W}cantSplit") is not None  # 备注 keep-together


def test_fallback_style_when_table_has_no_body_text(tmp_path):
    from docx import Document as NewDoc

    doc = NewDoc()
    doc.add_paragraph("封面")
    tbl = doc.add_table(rows=1, cols=1)
    tbl.rows[0].cells[0].paragraphs[0].add_run("实验步骤：")
    src = tmp_path / "bare.docx"
    doc.save(str(src))
    out = tmp_path / "bare_out.docx"
    edit_docx(src, [{"op": "fill_form", "sections": {"实验步骤": ["正文内容"]}}], out)
    p = next(p for p in body(out).iter(f"{W}p") if text(p) == "正文内容")
    fonts = p.find(f"{W}r/{W}rPr/{W}rFonts")
    assert wv(fonts, "eastAsia") == "宋体" and wv(fonts, "ascii") == "Times New Roman"
    assert wv(p.find(f"{W}r/{W}rPr/{W}sz")) == "21"


# --------------------------------------------------------------------------------------
# shipped example
# --------------------------------------------------------------------------------------


def _example_payload() -> dict:
    for name in ("fill_ops.json", "payload.json"):
        path = EXAMPLE_DIR / name
        if path.is_file():
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):  # an operations array
                data = next(op for op in data if op.get("op") == "fill_form")
            elif "operations" in data:
                data = next(op for op in data["operations"] if op.get("op") == "fill_form")
            return data
    pytest.skip("examples/lab_report has no payload JSON")


def _stage_example_images(payload: dict, base: Path) -> int:
    count = 0
    for blocks in (payload.get("sections") or {}).values():
        for b in blocks:
            if isinstance(b, dict) and b.get("type") == "image":
                make_png(base / b["path"], 1280, 720, (40, 44, 52))
                count += 1
    return count


@pytest.fixture
def example_filled(tmp_path: Path):
    if not EXAMPLE_TEMPLATE.is_file():
        pytest.skip("example template missing")
    template = tmp_path / "example_template.docx"
    shutil.copy(EXAMPLE_TEMPLATE, template)
    payload = _example_payload()
    n_images = _stage_example_images(payload, tmp_path)
    out = tmp_path / "example_filled.docx"
    res = fill_docx_inplace(template, payload, out, base_dir=tmp_path)
    return out, res, payload, n_images


def test_example_template_fill(example_filled):
    out, res, payload, n_images = example_filled
    assert Path(res["output_path"]) == out
    assert res["filled_cover_fields"] == list(payload["cover_fields"])
    assert res["unfilled_cover_fields"] == []
    assert sorted(res["filled_sections"]) == sorted(payload["sections"])
    assert res["unmatched_sections"] == []
    assert res["images_inserted"] == n_images

    for label, value in payload["cover_fields"].items():
        p = next(p for p in cover_paras(out) if label + "：" in text(p).replace(":", "："))
        assert value in underlined_texts(p), label

    tbl = first_table(out)
    for tc in tbl.iter(f"{W}tc"):
        heading = text(tc.find(f"{W}p")).strip().rstrip("：:")
        if heading in payload["sections"]:
            assert not any(is_red(r) for r in tc.iter(f"{W}r")), heading
            assert tc.findall(f"{W}p")[-1] is not None
    assert wv(tbl.find(f"{W}tblPr/{W}tblLayout"), "type") == "fixed"
    for tr in tbl.findall(f"{W}tr"):
        heading = text(tr.find(f"{W}tc/{W}p")).strip().rstrip("：:")
        if heading in payload.get("keep_together_headings", []):
            assert tr.find(f"{W}trPr/{W}cantSplit") is not None, heading
        tr_h = tr.find(f"{W}trPr/{W}trHeight")
        if heading in payload["sections"] and tr_h is not None:
            assert wv(tr_h, "hRule") != "exact"
    assert _cover_has_break(Document(str(out)).element.body) == (True, True)

    ids = [d.get("id") for d in body(out).iter("{%s}docPr" % NS["wp"])]
    assert len(ids) == len(set(ids)) >= n_images

    info = inspect_docx(out)
    for sec in info["form"]["table_sections"]:
        if sec["heading"] in payload["sections"]:
            assert sec["hint"] == "" and sec["empty"] is False


def test_example_template_untouched_cells_keep_text(example_filled):
    out, _, payload, _ = example_filled
    before = first_table(EXAMPLE_TEMPLATE)
    after = first_table(out)
    for tc_b, tc_a in zip(before.iter(f"{W}tc"), after.iter(f"{W}tc")):
        heading = text(tc_b.find(f"{W}p")).strip().rstrip("：:")
        if heading not in payload["sections"]:
            assert text(tc_a) == text(tc_b)


# --------------------------------------------------------------------------------------
# regressions for bugs found during the refactor review
# --------------------------------------------------------------------------------------


@pytest.mark.parametrize("label", ["专业", "实验时间"])
def test_cover_value_control_chars_stripped(synthetic_template, label):
    out = synthetic_template.with_name("ctrl.docx")
    edit_docx(synthetic_template, [{"op": "fill_form", "cover_fields": {label: "网\x01安"}}], out)
    assert underlined_texts(cover_para(out, label)) == ["网安"]


def test_cover_value_none_not_written_as_text(synthetic_template):
    out = synthetic_template.with_name("none.docx")
    edit_docx(synthetic_template, [{"op": "fill_form", "cover_fields": {"专业": None}}], out)
    assert "None" not in text(cover_para(out, "专"))
