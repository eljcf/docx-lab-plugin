<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="88" height="88" />

# docx-lab-plugin

**面向结构化 `.docx` 实验报告的原位 OOXML 模板填充、WPS Office 兼容清洗与免 Word 高保真 PDF 导出工具包。**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563.svg)](#快速开始)
[![License: MIT](https://img.shields.io/badge/license-MIT-10B981.svg)](./LICENSE)

[English](./README.md) | **简体中文**

[解决什么问题](#解决什么问题) &#183;
[效果展示](#效果展示) &#183;
[实现原理](#核心设计与实现原理) &#183;
[快速开始](#快速开始) &#183;
[MCP 与插件](#mcp-服务与-ai-agent-插件) &#183;
[评估基准](#评估与可复现基准) &#183;
[参与贡献](#参与贡献)

</div>

---

## 效果展示

以下效果由仓库内置示例 [`examples/lab_report/`](./examples/lab_report/) 直接生成 —— **全程无需安装 Microsoft Word、WPS Office 或手工排版**（点击任意页面即可查看完整 [`output_example.pdf`](./examples/lab_report/output_example.pdf)）：

<table>
  <thead>
    <tr>
      <th align="center" width="50%">处理前 — 原始模板（<code>template.docx</code>）</th>
      <th align="center" width="50%">处理后 — 原位填充与 WPS 清洗（<code>output_example.pdf</code>）</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td align="center">
        <a href="./examples/lab_report/template.docx">
          <img src="./docs/assets/before_template_page1.png" alt="原始模板第 1 页：空白封面槽位与正文表格首行溢出至封面页" width="380" />
        </a>
      </td>
      <td align="center">
        <a href="./examples/lab_report/output_example.pdf">
          <img src="./docs/assets/showcase/page_01.png" alt="处理后第 1 页：独立封面页、多槽位下划线完整保留" width="380" />
        </a>
      </td>
    </tr>
    <tr>
      <td><sub>碎片化空白封面槽位 · 缺少硬分页导致正文表格倒灌封面页 · 审计 <code>7/12</code></sub></td>
      <td><sub>封面独立分页 · <code>报告人/学号/班级</code> 3 段独立下划线完整保留 · 审计 <code>12/12</code> 通过</sub></td>
    </tr>
  </tbody>
</table>

| [![第 1 页：独立封面](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![第 2 页：克隆正文与代码块](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![第 3 页：净宽截图与图注](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![第 4 页：完整批阅签字栏](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| **第 1 页** · 独立封面 | **第 2 页** · 样式克隆与代码块 | **第 3 页** · 等比内嵌截图 | **第 4 页** · 批阅与备注栏 |

<details>
<summary>一键复现上述 4 页完整 PDF 的命令</summary>

```bash
uv run --extra preview docx-lab fill \
  examples/lab_report/template.docx \
  examples/lab_report/payload.json \
  -o /tmp/example_filled.docx \
  --audit \
  --pdf /tmp/example_filled.pdf
```

</details>

---

## 解决什么问题

在自动化生成高校课程实验报告、工程测试报告与机构标准 Word（`.docx`）表格时，通常会遇到四个实际工程痛点：

1. **无预置标签的原始模板高保真保留**：真实下发的 `.docx` 模板往往包含页眉页脚、首页不同设置、外粗内细双层边框、特定单元格内边距、碎片化封面 Run、同行多槽下划线（`报告人：___ 学号：___ 班级：___`）以及固定批阅签字区，且事先不包含模板占位符语法。
2. **WPS Office 跨端排版漂移**：在 Word 中正常的文档或脚本产物，在 WPS Office 中常出现尾随空格下划线消失、浮动图片错位、`tblGrid`/`tcW` 列宽偏移、`hRule="exact"` 固定行高裁切、中文字体回退以及重复绘图 ID 报错等问题。
3. **无 Word / WPS 环境下的高保真 PDF 导出与验收**：在很多 Windows、macOS、Linux 开发机或 CI 环境中未安装桌面办公套件，导致无法快速输出 PDF 并进行逐页视觉核查。
4. **为 AI Agent 提供确定性的文档执行接口**：AI 擅长执行实验、截取关键终端画面并输出结构化 JSON，将其与确定性的 OOXML 排版引擎解耦，才能稳定交付美观成品。

---

## 核心设计与实现原理

```mermaid
flowchart LR
    T["原始模板 (.docx)"] --> I["1. Inspector\n扫描封面槽位 · 红字提示 · WPS 隐患"]
    I --> P["2. 结构化 JSON Payload\ncover_fields · sections · keep_together"]
    P --> F["3. 原位 OOXML 补丁引擎\n克隆样式 DNA · 保留下划线 · 内嵌图与代码块"]
    F --> S["4. WPS 7 项兼容清洗\nulTrailSpace · 硬分页 · fixed 网格 · 唯一 ID"]
    S --> A["5. 12 项 OOXML 审计\n防 XXE 解析 · 12/12 全项体检"]
    A --> C["6. 免 Word PDF 渲染\nRust+Skia dxpdf · LibreOffice 回退 · PNG 预览"]
```

### 四项核心设计

- **原位 OOXML 微创编辑**：仅修改待填封面 Run 与目标正文单元格，其余 XML 部件（页眉页脚、页码域、表格边框、内边距、批阅签字栏）原样保留且不产生多余幽灵部件。
- **样式 DNA 自动克隆**：自动从原表已有正文段落提取 `<w:pPr>` 与 `<w:rPr>`，使新增步骤与结论在字号、行距、首行缩进和中文字体上与原模板浑然一体。
- **WPS 兼容清洗 + 12 项确定性审计**：保存前自动执行 7 项面向 WPS Office 的底层 XML 规范化修复，再由 `audit_docx()` 做 12 项硬核校验（支持 `--strict` 退出码门禁）。
- **零办公套件跨平台 PDF 导出**：默认内置预编译的 [`dxpdf`](https://github.com/nerdy-pro/dxpdf)（Rust + Skia）引擎，无需安装 Word、WPS 或 Rust 编译器；在 `engine="auto"` 模式下自动支持本机 LibreOffice（`soffice`）回退。

<details>
<summary>展开查看 7 项 WPS 清洗与 12 项 OOXML 自动化审计明细</summary>

| # | 清洗项 / 审计指标 | 解决的问题与保障 |
| :-: | :--- | :--- |
| 1 | 尾随空格下划线 (`wps_ul_trail_space`) | 向 `word/settings.xml` 注入 `w:compat/w:ulTrailSpace`，解决 WPS 忽略行尾空格下划线导致封面横线变短 |
| 2 | 封面硬分页隔离 (`cover_page_break`) | 在首张正文表前一段末尾精准注入 `<w:br w:type="page"/>`（不产生多余空白页），根治表格首行倒灌封面 |
| 3 | 固定表宽与网格同步 (`table_fixed_layout`) | 按严格 OOXML `CT_TblPr` 子元素顺序写入 `<w:tblLayout w:type="fixed"/>`，并兼容 `gridSpan`/`vMerge` 合并单元格同步 `tblGrid`/`tcW` |
| 4 | 行高防裁切与尾块防撕裂 (`exact_row_height`) | 自动将内容行及未触碰长行的 `hRule="exact"` 放宽为 `"atLeast"`；为 `指导教师批阅意见`、`备注` 等紧凑尾块注入 `w:cantSplit` |
| 5 | 净宽自适应内嵌图与图注绑定 (`inline_images_only`, `image_width_fit`) | 强制使用 `wp:inline`（`anchor=0`），原生解析 PNG/JPEG 尺寸按容器净宽（`tcW - leftMar - rightMar`）等比缩放并约束竖图高度上限（`<= 11.5 cm`），通过 `keep_with_next` 绑定图注 |
| 6 | 全局唯一绘图 ID (`unique_drawing_ids`) | 全文档递增重排 `wp:docPr` 与 `pic:cNvPr` 唯一 ID，消除重复 ID 导致的打开修复警告 |
| 7 | 显式中文字体与结构完整性 (`east_asia_font_coverage`, `no_residual_red_hints`, `xml_and_media_integrity`, `header_footer_integrity`, `table_borders`) | 为编辑/新增 Run 显式写入 `w:eastAsia`/`w:ascii`/`w:hAnsi`、清理红字提示、启用防 XXE 解析器核验全部 XML 与媒体 `rId` 无悬空引用、确保零多余页眉页脚部件 |

</details>

---

## 快速开始

需安装 **Python 3.10+** 与 [`uv`](https://docs.astral.sh/uv/)，在 **Windows / macOS / Linux** 上体验一致，无需 Microsoft Word、WPS 或 Rust 编译环境。

### 1. 安装

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin

# 安装核心 CLI、Python SDK、MCP Server 与 Rust dxpdf 引擎
uv sync

# 可选：附加 PyMuPDF，用于渲染 PDF 逐页 PNG 预览图及运行评估脚本
uv sync --extra preview
```

### 2. 直接运行内置完整示例（`examples/lab_report/`）

```bash
# 第一步：扫描模板封面槽位、表格红字提示与 WPS 排版风险
uv run docx-lab inspect examples/lab_report/template.docx --out slots.json

# 第二步：原位填充 + WPS 清洗 + 12 项审计 + 一步导出 PDF
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx \
  --audit \
  --pdf report_filled.pdf

# 第三步：严格门禁审计，或导出 150 DPI 逐页 PNG 供视觉验收
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

> [!TIP]
> **Windows PowerShell**：将行末续行符 `\` 替换为 `` ` ``（反引号）或合并为单行即可运行。`payload.json` 中的相对图片路径同时兼容 `/` 与 `\` 分隔符，CLI 已内置 Windows 控制台 UTF-8 安全配置。

<details>
<summary>第二步实际运行 JSON 输出示例（节选）</summary>

```json
{
  "output_path": "report_filled.docx",
  "filled_cover_fields": ["专业", "报告人", "学号", "班级", "实验时间", "实验报告提交时间"],
  "filled_sections": ["实验步骤与结果", "实验结论"],
  "images_inserted": 2,
  "sanitized": true,
  "audit": { "passed": true, "pass_count": 12, "total_checks": 12, "issues": [] },
  "pdf": { "pdf_path": "report_filled.pdf", "engine": "dxpdf", "size_bytes": 406582, "elapsed_ms": 286.2 }
}
```

</details>

### 3. Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
summary = fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
audit = audit_docx("report_filled.docx")
assert audit["passed"], audit["issues"]

pdf_info = convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
png_pages = render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

---

## MCP 服务与 AI Agent 插件

本仓库同时提供通用的 **FastMCP Stdio Server**（`docx-lab-mcp`，兼容 `mcp` v1 与 v2）以及标准的 **Antigravity Plugin Bundle**（含 `plugin.json`、`mcp_config.json`、`skills/lab-report-docx/SKILL.md`、`assets/logo.svg`）。

| MCP 工具名 | 功能说明 |
| :--- | :--- |
| `inspect_docx_template` | 扫描模板封面字段、可填表格区、红字提示、单元格净宽与 WPS 风险诊断 |
| `fill_docx_report` | 按 JSON Payload 原位填充模板，默认执行 WPS 清洗与 12 项审计，可选一步导出 PDF |
| `audit_docx_wps` | 对任意 `.docx` 执行 12 项底层 OOXML 保真度与 WPS 兼容性审计 |
| `convert_docx_to_pdf` | 导出 PDF（`auto` / `dxpdf` / `libreoffice`），可选输出逐页 PNG 供 Agent 视觉复核 |

- **Antigravity 插件**：将本仓库克隆或软链接至 `~/.gemini/config/plugins/docx-lab-plugin`（或工作区 `.agents/plugins/docx-lab-plugin`）。
- **Claude Code**：
  ```bash
  claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp
  ```
- **使用 MCP Inspector 本地调试**：
  ```bash
  npx @modelcontextprotocol/inspector uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp
  ```

<details>
<summary>Cursor / Claude Desktop 配置示例（macOS / Linux / Windows）</summary>

```json
{
  "mcpServers": {
    "docx-lab-plugin": {
      "command": "uv",
      "args": ["run", "--directory", "/ABSOLUTE/PATH/TO/docx-lab-plugin", "docx-lab-mcp"]
    }
  }
}
```

Windows 路径示例：将目录写为 `"C:/Users/YourName/docx-lab-plugin"` 或双反斜杠路径。

</details>

---

## 评估与可复现基准

下表所有数据均由仓库内置评估脚本 [`eval/run_eval.py`](./eval/run_eval.py) 实测生成，原始结果保留于 [`eval/results/latest.json`](./eval/results/latest.json)。完整环境说明、指标定义与注意事项见 [`BENCHMARKS.md`](./BENCHMARKS.md)。

| 评估场景 | 清洗前审计 | 清洗后审计 | PDF 有效性 / 页数 | `dxpdf` 中位耗时（Darwin arm64） | 结果 |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report`（内置实验报告示例） | `7/12` | **`12/12`** | 有效 / 4 页 | `191.4 ms` | PASS |
| `complex_merged_stress`（横纵合并表、OMML 公式、`tblHeader`） | `7/12` | **`12/12`** | 有效 / 3 页 | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait`（无参考正文、竖图高度上限、未触碰固定行高） | — | **`12/12`** | 有效 / 2 页 | `97.9 ms` | PASS |
| `negative_robustness`（损坏 ZIP 拦截、未清洗严格审计失败、缺失图片异常） | — | **3/3 通过** | — | — | PASS |

本地一键复现全部评估与跨平台单元测试：

```bash
uv run --extra dev pytest -v
uv run --extra dev python eval/run_eval.py --check
```

---

## 适用范围、已知边界与安全说明

- **适用范围**：`.docx`（OOXML）格式的高校实验报告、测试报告与结构化表单模板，支持封面多槽下划线、正文段落、代码块、PNG/JPEG 截图、合并单元格、基础 OMML 数学公式及页眉页脚。
- **已知边界**：
  - 旧版二进制 `.doc` 文件需先转换为 `.docx`（例如通过 LibreOffice 无头转换）后再处理。
  - 高度定制的 Word 专有图形（如 WordArt 艺术字、SmartArt、复杂浮动环绕文本框）在轻量引擎下可能存在版式微差，本机装有 LibreOffice 时可通过 `--engine libreoffice` 切换完整套件渲染。
  - PDF 中文字形渲染依赖系统已安装的中文字体（Windows/macOS 默认具备常见中文字体；精简 Linux 服务器建议补充 Noto / 思源字体）。

> [!IMPORTANT]
> **本地优先与安全机制**：全部解析、填充与 PDF 转换均在本地离线完成，无外部遥测上传；审计器强制启用防 XXE XML 解析（`resolve_entities=False, no_network=True`），子进程调用严格禁用 `shell=True`。详情见 [`SECURITY.md`](./SECURITY.md)。

---

## 参与贡献

欢迎提交匿名化的真实 `.docx` 边界模板、WPS 兼容性修复、测试用例与文档改进。提交 PR 前请先阅读 [`CONTRIBUTING.md`](./CONTRIBUTING.md)。

## 致谢

`docx-lab-plugin` 的实现依托于以下优秀的开源项目与社区生态：
- [`python-docx`](https://github.com/python-openxml/python-docx) 与 [`lxml`](https://lxml.de/) — OOXML 文档包与底层 XML 树操作基础
- [`dxpdf`](https://github.com/nerdy-pro/dxpdf) — 轻量级 MIT 开源 Rust + Skia DOCX 转 PDF 引擎
- [`PyMuPDF`](https://github.com/pymupdf/PyMuPDF) — 高速 PDF 页面光栅化与视觉预览支持
- [`Model Context Protocol Python SDK`](https://github.com/modelcontextprotocol/python-sdk) — 标准化 AI Agent 工具通信协议
- [`LibreOffice`](https://www.libreoffice.org/) — 可选的完整办公套件无头 PDF 转换回退引擎
- [`uv`](https://github.com/astral-sh/uv) — 高速、可复现的跨平台 Python 环境与依赖管理

## 开源协议

本项目基于 [MIT License](./LICENSE) 开源。版本更新记录见 [`CHANGELOG.md`](./CHANGELOG.md)。
