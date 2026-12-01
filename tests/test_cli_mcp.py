"""End-to-end tests for the CLI (`uv run docx-lab`) and FastMCP server (`mcp_server.py`)."""

from __future__ import annotations

import asyncio
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from docx_lab_plugin import mcp_server

REPO_ROOT = Path(__file__).resolve().parent.parent


def _run_cli(args: list[str], cwd: Path | None = None) -> subprocess.CompletedProcess[str]:
    uv_bin = shutil.which("uv")
    if uv_bin:
        cmd = [uv_bin, "run", "--no-sync", "docx-lab", *args]
    else:
        cmd = [sys.executable, "-m", "docx_lab_plugin.cli", *args]

    env = os.environ.copy()
    env.setdefault("PYTHONIOENCODING", "utf-8")
    return subprocess.run(
        cmd,
        cwd=str(cwd or REPO_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        env=env,
        check=False,
    )


def test_cli_end_to_end_inspect_fill_audit_pdf(
    synthetic_template: Path,
    sample_png: Path,
    sample_jpeg: Path,
    tmp_path: Path,
) -> None:
    # 1. inspect --out
    slots_json = tmp_path / "slots.json"
    p_inspect = _run_cli(["inspect", str(synthetic_template), "--out", str(slots_json)])
    assert p_inspect.returncode == 0, p_inspect.stderr
    inspect_out = json.loads(p_inspect.stdout)
    assert slots_json.is_file()
    assert json.loads(slots_json.read_text(encoding="utf-8")) == inspect_out
    assert any(f["label"] == "报告人" for f in inspect_out["cover_fields"])

    # 2. audit --strict on raw unsanitized template MUST return exit code 1
    p_audit_raw = _run_cli(["audit", str(synthetic_template), "--strict"])
    assert p_audit_raw.returncode == 1
    raw_audit = json.loads(p_audit_raw.stdout)
    assert raw_audit["passed"] is False

    # 3. fill --pdf --audit (also tests Windows-style relative image path relative to payload.json!)
    payload_path = tmp_path / "payload.json"
    payload = {
        "cover_fields": {
            "专业": "网络空间安全",
            "报告人": "张明远",
            "学号": "2023150042",
            "班级": "网安2班",
            "实验时间": "2026年12月01日",
        },
        "sections": {
            "实验步骤与结果": [
                {"type": "subheading", "text": "1. CLI 端到端测试"},
                {"type": "paragraph", "text": "通过 CLI 完成原位填充、WPS 清洗、审计与 PDF 渲染。"},
                {"type": "code", "text": "docx-lab fill template.docx payload.json -o out.docx --audit"},
                {
                    "type": "image",
                    "path": "imgs\\sample_landscape.png",
                    "caption": "图 1  CLI PNG 截图测试",
                },
                {
                    "type": "image",
                    "path": "imgs\\nested\\sample_photo.jpg",
                    "caption": "图 2  CLI JPEG 截图测试",
                },
            ],
            "实验结论": [
                {"type": "paragraph", "text": "CLI 全流程执行成功。"},
            ],
        },
        "keep_together_headings": ["指导教师批阅意见"],
    }
    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    filled_docx = tmp_path / "report_filled.docx"
    filled_pdf = tmp_path / "report_filled.pdf"
    p_fill = _run_cli(
        [
            "fill",
            str(synthetic_template),
            str(payload_path),
            "-o",
            str(filled_docx),
            "--pdf",
            str(filled_pdf),
            "--engine",
            "dxpdf",
            "--audit",
        ]
    )
    assert p_fill.returncode == 0, p_fill.stderr
    fill_out = json.loads(p_fill.stdout)
    assert fill_out["images_inserted"] == 2
    assert fill_out["sanitized"] is True
    assert fill_out["audit"]["passed"] is True
    assert fill_out["audit"]["pass_count"] == 12
    assert fill_out["pdf"]["engine"] == "dxpdf"
    assert filled_docx.is_file()
    assert filled_pdf.is_file() and filled_pdf.read_bytes()[:4] == b"%PDF"

    # 4. audit --strict on filled docx MUST return exit code 0
    p_audit_ok = _run_cli(["audit", str(filled_docx), "--strict"])
    assert p_audit_ok.returncode == 0, p_audit_ok.stderr
    ok_audit = json.loads(p_audit_ok.stdout)
    assert ok_audit["passed"] is True
    assert ok_audit["pass_count"] == 12

    # 5. pdf --preview-dir --dpi
    pdf2 = tmp_path / "report_from_pdf_cmd.pdf"
    preview_dir = tmp_path / "cli_previews"
    p_pdf = _run_cli(
        [
            "pdf",
            str(filled_docx),
            "-o",
            str(pdf2),
            "--engine",
            "auto",
            "--preview-dir",
            str(preview_dir),
            "--dpi",
            "120",
        ]
    )
    assert p_pdf.returncode == 0, p_pdf.stderr
    pdf_out = json.loads(p_pdf.stdout)
    assert pdf_out["engine"] == "dxpdf"
    assert len(pdf_out["preview_pages"]) >= 2
    for png_path in pdf_out["preview_pages"]:
        assert Path(png_path).is_file()


def test_mcp_server_registers_all_4_tools_and_executes_handlers(
    synthetic_template: Path,
    sample_png: Path,
    tmp_path: Path,
) -> None:
    assert mcp_server.mcp.name == "docx-lab-plugin"

    # Verify all 4 tools are registered via FastMCP/MCPServer list_tools()
    tools = asyncio.run(mcp_server.mcp.list_tools())
    tool_names = {t.name for t in tools}
    expected_tools = {
        "inspect_docx_template",
        "fill_docx_report",
        "audit_docx_wps",
        "convert_docx_to_pdf",
    }
    assert expected_tools == tool_names

    # 1. inspect_docx_template
    inspected = json.loads(mcp_server.inspect_docx_template(str(synthetic_template)))
    assert "cover_fields" in inspected
    assert "table_slots" in inspected
    assert len(inspected["diagnostics"]) >= 3

    # 2. fill_docx_report (with PDF export)
    out_docx = tmp_path / "mcp_filled.docx"
    out_pdf = tmp_path / "mcp_filled.pdf"
    payload_str = json.dumps(
        {
            "cover_fields": {
                "专业": "人工智能",
                "报告人": "陈思远",
                "学号": "2023998877",
                "班级": "AI-1班",
                "实验时间": "2026年12月01日",
            },
            "sections": {
                "实验步骤与结果": [
                    {"type": "subheading", "text": "1. MCP 工具调用验证"},
                    {"type": "paragraph", "text": "通过 FastMCP 工具直接完成模板填充与 PDF 导出。"},
                    {"type": "image", "path": str(sample_png), "caption": "图 1  MCP 图片测试"},
                ],
                "实验结论": [
                    {"type": "paragraph", "text": "MCP 4 工具链路验证通过。"},
                ],
            },
        },
        ensure_ascii=False,
    )
    filled = json.loads(
        mcp_server.fill_docx_report(
            template_path=str(synthetic_template),
            payload_json=payload_str,
            output_path=str(out_docx),
            sanitize_wps=True,
            export_pdf_path=str(out_pdf),
            pdf_engine="auto",
        )
    )
    assert filled["sanitized"] is True
    assert filled["images_inserted"] == 1
    assert filled["audit"]["passed"] is True
    assert filled["audit"]["pass_count"] == 12
    assert filled["pdf"]["engine"] == "dxpdf"
    assert out_pdf.is_file()

    # 3. audit_docx_wps
    audited = json.loads(mcp_server.audit_docx_wps(str(out_docx)))
    assert audited["passed"] is True
    assert audited["pass_count"] == 12

    # 4. convert_docx_to_pdf (with preview_dir)
    preview_dir = tmp_path / "mcp_previews"
    pdf_out2 = tmp_path / "mcp_converted.pdf"
    converted = json.loads(
        mcp_server.convert_docx_to_pdf(
            docx_path=str(out_docx),
            pdf_path=str(pdf_out2),
            engine="dxpdf",
            preview_dir=str(preview_dir),
            dpi=120,
        )
    )
    assert converted["engine"] == "dxpdf"
    assert len(converted["preview_pages"]) >= 2
    assert all(Path(p).is_file() for p in converted["preview_pages"])

    # Invalid JSON / dpi error checks
    with pytest.raises(ValueError, match="Invalid payload_json"):
        mcp_server.fill_docx_report(str(synthetic_template), "{bad json", str(tmp_path / "x.docx"))
    with pytest.raises(ValueError, match="dpi"):
        mcp_server.convert_docx_to_pdf(str(out_docx), str(tmp_path / "x.pdf"), dpi=0)
