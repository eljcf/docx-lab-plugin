"""inspect_docx, the CLI, the MCP server and the schema-order guard itself."""

from __future__ import annotations

import asyncio
import json
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

from docx_lab_plugin import __version__, create_docx, edit_docx, fill_docx_inplace, inspect_docx
from docx_lab_plugin.cli import main as cli_main

from .conftest import NS, schema_order_violations
from .test_edit import build_edit_doc, para_texts, text, top_paras, top_tables

W = "{%s}" % NS["w"]


# --------------------------------------------------------------------------------------
# inspect
# --------------------------------------------------------------------------------------


@pytest.fixture
def edit_doc(tmp_path: Path) -> Path:
    return build_edit_doc(tmp_path / "doc.docx")


def test_inspect_basic_shape(edit_doc):
    info = inspect_docx(edit_doc)
    assert set(info) >= {"file", "sections", "default_font", "paragraphs", "tables", "outline", "headers_footers"}
    assert info["paragraphs"] == 11 and info["tables"] == 2
    assert len(info["sections"]) == 2
    assert info["sections"][0]["page_cm"][0] > 0
    assert "页眉 Alpha" in info["headers_footers"] and "页脚 Alpha" in info["headers_footers"]
    assert "truncated" not in info
    # no cover blanks; the only "form slot" is the table cell holding a red hint
    assert info["form"]["cover_fields"] == []
    assert [(s["table"], s["row"], s["col"]) for s in info["form"]["table_sections"]] == [(0, 1, 1)]
    plain = edit_doc.with_name("plain.docx")
    create_docx({"blocks": ["没有表单的文档"]}, plain)
    assert "form" not in inspect_docx(plain)
    heads = {i["text"]: i["heading"] for i in info["outline"] if "heading" in i}
    assert heads == {"第一章 引言": 1, "第二章 方法": 1, "2.1 小节": 2, "第三章 结论": 1}
    brk = next(i for i in info["outline"] if i.get("text") == "分节段落")
    assert brk["section_break"] is True


def test_outline_indices_match_editor_locators(edit_doc):
    info = inspect_docx(edit_doc)
    paras = top_paras(edit_doc)
    tables = top_tables(edit_doc)
    for item in info["outline"]:
        if "p" in item:
            assert text(paras[item["p"]]).strip() == item.get("text", ""), item
        else:
            tbl = tables[item["table"]]
            assert item["rows"] == len(tbl.findall(f"{W}tr"))
            assert item["cells"][0][0] == text(tbl.find(f"{W}tr/{W}tc"))

    # Drive real edits from the inspected indices.
    target = next(i for i in info["outline"] if i.get("text") == "小节内容 Alpha")
    t_item = [i for i in info["outline"] if "table" in i][-1]
    out = edit_doc.with_name("by_index.docx")
    edit_docx(edit_doc, [
        {"op": "replace_paragraph", "target": {"paragraph_index": target["p"]}, "text": "按索引替换"},
        {"op": "set_cell", "table": t_item["table"], "row": 0, "col": 0, "text": "按索引写入"},
    ], out)
    assert para_texts(out)[target["p"]] == "按索引替换"
    assert text(top_tables(out)[t_item["table"]].find(f"{W}tr/{W}tc")) == "按索引写入"
    # indices stay valid for untouched paragraphs after an in-place edit
    info2 = inspect_docx(out)
    assert [i.get("p") for i in info2["outline"]] == [i.get("p") for i in info["outline"]]


def test_outline_counts_empty_paragraphs(tmp_path):
    doc = Document()
    doc.add_paragraph("A")
    doc.add_paragraph("")
    doc.add_paragraph("B")
    path = tmp_path / "gaps.docx"
    doc.save(str(path))
    info = inspect_docx(path)
    assert [(i["p"], i["text"]) for i in info["outline"]] == [(0, "A"), (2, "B")]
    out = tmp_path / "gaps_out.docx"
    edit_docx(path, [{"op": "replace_paragraph", "target": {"paragraph_index": 2}, "text": "C"}], out)
    assert [p.text for p in Document(str(out)).paragraphs] == ["A", "", "C"]


def test_max_items_truncation(edit_doc):
    info = inspect_docx(edit_doc, max_items=3)
    assert len(info["outline"]) == 3
    assert info["truncated"] is True
    assert info["paragraphs"] == 11 and info["tables"] == 2  # counts stay complete


def test_inspect_lists_and_images(tmp_path, sample_png):
    out = tmp_path / "c.docx"
    create_docx({"blocks": [
        {"type": "bullet_list", "items": ["a"]},
        {"type": "image", "path": str(sample_png)},
        {"type": "table", "rows": [[str(i)] for i in range(12)], "header": False},
    ]}, out)
    info = inspect_docx(out)
    assert info["outline"][0]["list"] is True
    assert info["outline"][1]["images"] == 1
    tbl = info["outline"][2]
    assert tbl["rows"] == 12 and len(tbl["cells"]) == 8 and tbl["more_rows"] == 4
    assert info["default_font"]["east_asia"] == "宋体"
    assert info["default_font"]["size_pt"] == 12


def test_inspect_form_synthetic(synthetic_template):
    form = inspect_docx(synthetic_template)["form"]
    labels = [f["label"] for f in form["cover_fields"]]
    for lbl in ("课程名称", "专业", "报告人", "学号", "班级", "实验时间"):
        assert lbl in labels
    assert not any("http" in lbl or lbl.isdigit() for lbl in labels)
    course = next(f for f in form["cover_fields"] if f["label"] == "课程名称")
    assert course == {"label": "课程名称", "value": "计算机安全导论", "underlined": True}
    major = next(f for f in form["cover_fields"] if f["label"] == "专业")
    assert major["underlined"] is True and major["value"] == ""
    secs = {s["heading"]: s for s in form["table_sections"]}
    assert secs["实验步骤与结果"]["empty"] is True
    assert "请逐条记录" in secs["实验步骤与结果"]["hint"]
    assert secs["实验原理"]["empty"] is False
    assert secs["思考题解答"]["empty"] is True
    assert (secs["实验结论"]["table"], secs["实验结论"]["row"], secs["实验结论"]["col"]) == (0, 2, 0)


def test_inspect_form_edge(edge_case_template):
    form = inspect_docx(edge_case_template)["form"]
    by_label = {f["label"]: f for f in form["cover_fields"]}
    assert by_label["姓名"]["underlined"] is False
    assert by_label["学院"]["underlined"] is True
    assert "指导教师" in by_label
    secs = {s["heading"]: s for s in form["table_sections"]}
    assert secs["实验过程记录"]["col"] == 1 and secs["实验过程记录"]["empty"] is True


def test_inspect_headings_without_heading_styles(tmp_path):
    """Heading emulation (no heading styles) still yields outline levels the editor understands."""
    doc = Document()
    styles = doc.styles.element
    for st in list(styles.findall(f"{W}style")):
        name = st.find(f"{W}name")
        if name is not None and name.get(f"{W}val", "").lower().startswith(("heading", "title")):
            styles.remove(st)
    doc.add_paragraph("正文")
    src = tmp_path / "nostyles.docx"
    doc.save(str(src))
    out = tmp_path / "nostyles_out.docx"
    edit_docx(src, [{"op": "insert", "at": "end", "blocks": [
        {"type": "heading", "text": "二级标题", "level": 2},
        {"type": "paragraph", "text": "其下正文"},
    ]}], out)
    info = inspect_docx(out)
    h = next(i for i in info["outline"] if i.get("text") == "二级标题")
    assert h["heading"] == 2
    p = top_paras(out)[h["p"]]
    assert p.find(f"{W}pPr/{W}outlineLvl").get(f"{W}val") == "1"
    assert p.find(f"{W}pPr/{W}keepNext") is not None
    assert p.find(f"{W}r/{W}rPr/{W}b") is not None
    out2 = tmp_path / "nostyles_out2.docx"
    edit_docx(out, [{"op": "insert", "section_end": {"heading": "二级标题"}, "text": "节尾"}], out2)
    assert para_texts(out2)[-1] == "节尾"


# --------------------------------------------------------------------------------------
# fill_docx_inplace wrapper
# --------------------------------------------------------------------------------------


def test_fill_docx_inplace_wrapper(synthetic_template):
    out = synthetic_template.with_name("wrapped.docx")
    res = fill_docx_inplace(
        synthetic_template,
        {"cover_fields": {"专业": "安全"}, "sections": {"实验结论": ["好"]}, "ignored": 1},
        out,
    )
    assert res["output_path"] == str(out)
    assert res["filled_cover_fields"] == ["专业"] and res["filled_sections"] == ["实验结论"]
    assert "op" in res and res["op"] == "fill_form"
    with pytest.raises(ValueError, match="overwrite"):
        fill_docx_inplace(synthetic_template, {"cover_fields": {"专业": "x"}}, synthetic_template)


# --------------------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------------------


def test_cli_inspect(edit_doc, capsys):
    assert cli_main(["inspect", str(edit_doc), "--max-items", "2"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert len(data["outline"]) == 2 and data["truncated"] is True


def test_cli_edit_and_create(tmp_path, edit_doc, capsys):
    ops = tmp_path / "ops.json"
    ops.write_text(json.dumps([{"op": "replace_text", "find": "引言", "replace": "序言"}], ensure_ascii=False), encoding="utf-8")
    out = tmp_path / "cli_out.docx"
    assert cli_main(["edit", str(edit_doc), str(ops), "-o", str(out)]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["results"][0]["replacements"] == 1
    assert para_texts(out)[0] == "第一章 序言"

    wrapped = tmp_path / "wrapped.json"
    wrapped.write_text(
        json.dumps({"operations": [{"op": "insert", "at": "end", "text": "CLI 追加"}]}, ensure_ascii=False),
        encoding="utf-8-sig",  # BOM tolerated
    )
    assert cli_main(["edit", str(out), str(wrapped), "--overwrite", "-o", str(out)]) == 0
    capsys.readouterr()
    assert para_texts(out)[-1] == "CLI 追加"

    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"blocks": [{"type": "title", "text": "命令行"}]}, ensure_ascii=False), encoding="utf-8")
    created = tmp_path / "cli_created.docx"
    assert cli_main(["create", str(spec), "-o", str(created)]) == 0
    assert json.loads(capsys.readouterr().out)["output_path"] == str(created)
    assert Document(str(created)).paragraphs[0].text == "命令行"
    # second create without --overwrite fails cleanly
    assert cli_main(["create", str(spec), "-o", str(created)]) == 1
    assert "already exists" in capsys.readouterr().err


def test_cli_relative_image_resolves_against_json_folder(tmp_path, capsys):
    from .conftest import make_png

    (tmp_path / "job").mkdir()
    make_png(tmp_path / "job" / "pic.png", 20, 10)
    spec = tmp_path / "job" / "spec.json"
    spec.write_text(json.dumps({"blocks": [{"type": "image", "path": "pic.png"}]}), encoding="utf-8")
    out = tmp_path / "img.docx"
    assert cli_main(["create", str(spec), "-o", str(out)]) == 0
    assert json.loads(capsys.readouterr().out)["images"] == 1


@pytest.mark.parametrize(
    "argv_factory",
    [
        lambda d, t: ["inspect", str(t / "missing.docx")],
        lambda d, t: ["inspect", str(t / "garbage.docx")],
        lambda d, t: ["edit", str(d), str(t / "bad_ops.json"), "-o", str(t / "x.docx")],
        lambda d, t: ["edit", str(d), str(t / "invalid.json"), "-o", str(t / "x.docx")],
        lambda d, t: ["edit", str(d), str(t / "nope.json")],
        lambda d, t: ["create", str(t / "bad_spec.json"), "-o", str(t / "y.docx")],
    ],
)
def test_cli_errors_exit_1(tmp_path, edit_doc, capsys, argv_factory):
    (tmp_path / "garbage.docx").write_bytes(b"garbage")
    (tmp_path / "bad_ops.json").write_text(json.dumps([{"op": "explode"}]), encoding="utf-8")
    (tmp_path / "invalid.json").write_text("{not json", encoding="utf-8")
    (tmp_path / "bad_spec.json").write_text(json.dumps({"blocks": []}), encoding="utf-8")
    assert cli_main(argv_factory(edit_doc, tmp_path)) == 1
    assert capsys.readouterr().err.startswith("Error:")
    assert not (tmp_path / "x.docx").exists() and not (tmp_path / "y.docx").exists()


def test_cli_version_and_usage(capsys):
    with pytest.raises(SystemExit) as exc:
        cli_main(["--version"])
    assert exc.value.code == 0
    assert __version__ in capsys.readouterr().out
    with pytest.raises(SystemExit) as exc:
        cli_main([])
    assert exc.value.code == 2


# --------------------------------------------------------------------------------------
# MCP
# --------------------------------------------------------------------------------------


def _tool_text(result) -> str:
    """FastMCP.call_tool returns a CallToolResult (new SDK) or (content, structured) / list (old)."""
    content = getattr(result, "content", None)
    if content is None:
        content = result[0] if isinstance(result, tuple) else result
    return "".join(getattr(c, "text", "") for c in content)


def test_mcp_tools_registered():
    from docx_lab_plugin import mcp_server

    tools = asyncio.run(mcp_server.mcp.list_tools())
    names = {t.name for t in tools}
    assert names == {"inspect_docx_structure", "edit_docx_file", "create_docx_file"}
    if hasattr(mcp_server.mcp, "version"):
        assert mcp_server.mcp.version == __version__
    for t in tools:
        assert t.description and len(t.description) > 40


def test_mcp_functions_with_json_strings(tmp_path, edit_doc):
    from docx_lab_plugin import mcp_server

    info = json.loads(mcp_server.inspect_docx_structure(str(edit_doc), max_items=5))
    assert len(info["outline"]) == 5

    out = tmp_path / "mcp_edit.docx"
    ops = json.dumps([{"op": "replace_text", "find": "引言", "replace": "导言"}], ensure_ascii=False)
    res = json.loads(mcp_server.edit_docx_file(str(edit_doc), ops, str(out)))
    assert res["results"][0]["replacements"] == 1
    assert para_texts(out)[0] == "第一章 导言"
    # empty output_path -> default <name>_edited.docx
    res = json.loads(mcp_server.edit_docx_file(str(edit_doc), ops))
    assert res["output_path"].endswith("doc_edited.docx")
    # dict/list payloads are accepted too
    res = json.loads(mcp_server.edit_docx_file(str(edit_doc), [{"op": "delete", "target": "继承样式"}], str(out), overwrite=True))
    assert res["results"][0]["deleted"] == 1

    created = tmp_path / "mcp_created.docx"
    res = json.loads(mcp_server.create_docx_file(json.dumps({"blocks": ["你好"]}, ensure_ascii=False), str(created)))
    assert res["output_path"] == str(created)
    assert Document(str(created)).paragraphs[0].text == "你好"

    with pytest.raises(ValueError, match="operations_json is not valid JSON"):
        mcp_server.edit_docx_file(str(edit_doc), "[oops", str(out))
    with pytest.raises(ValueError, match="spec_json is not valid JSON"):
        mcp_server.create_docx_file("{", str(tmp_path / "z.docx"))


def test_mcp_call_tool_roundtrip(tmp_path, edit_doc):
    from docx_lab_plugin import mcp_server

    created = tmp_path / "via_call_tool.docx"
    spec = json.dumps({"blocks": [{"type": "heading", "text": "工具调用", "level": 1}]}, ensure_ascii=False)
    result = asyncio.run(mcp_server.mcp.call_tool("create_docx_file", {"spec_json": spec, "output_path": str(created)}))
    assert json.loads(_tool_text(result))["output_path"] == str(created)
    result = asyncio.run(mcp_server.mcp.call_tool("inspect_docx_structure", {"docx_path": str(created)}))
    info = json.loads(_tool_text(result))
    assert info["outline"][0] == {"p": 0, "text": "工具调用", "heading": 1, "style": "heading 1"}


# --------------------------------------------------------------------------------------
# guard self-test
# --------------------------------------------------------------------------------------


def test_schema_order_helper_detects_violations():
    bad = etree.fromstring(
        f'<w:document xmlns:w="{NS["w"]}"><w:body><w:p><w:pPr><w:jc w:val="center"/><w:pStyle w:val="a"/>'
        '<w:ext/></w:pPr><w:r><w:rPr><w:sz w:val="2"/><w:b/></w:rPr></w:r></w:p>'
        '<w:tbl><w:tblPr><w:tblLook/><w:tblBorders/></w:tblPr></w:tbl></w:body></w:document>'
    )
    problems = schema_order_violations(bad, "doc")
    assert len(problems) == 3
    assert any("pStyle after jc" in p for p in problems)
    assert any("b after sz" in p for p in problems)
    assert any("tblBorders after tblLook" in p for p in problems)
    good = etree.fromstring(
        f'<w:settings xmlns:w="{NS["w"]}"><w:zoom/><w:compat><w:ulTrailSpace/><w:useFELayout/>'
        '<w:compatSetting/></w:compat><w:rsids/></w:settings>'
    )
    assert schema_order_violations(good) == []
    swapped = etree.fromstring(
        f'<w:settings xmlns:w="{NS["w"]}"><w:compat><w:compatSetting/><w:ulTrailSpace/></w:compat></w:settings>'
    )
    assert schema_order_violations(swapped) == [": <w:compat> has ulTrailSpace after compatSetting"]


def test_cli_malformed_ops_exit_1(tmp_path, edit_doc, capsys):
    ops = tmp_path / "shape.json"
    ops.write_text(json.dumps([{"op": "insert", "at": "end", "blocks": 5}]), encoding="utf-8")
    assert cli_main(["edit", str(edit_doc), str(ops), "-o", str(tmp_path / "x.docx")]) == 1
    assert capsys.readouterr().err.startswith("Error:")
