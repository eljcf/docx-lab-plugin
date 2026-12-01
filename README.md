<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="76" height="76" />

# docx-lab-plugin

**面向结构化 `.docx` 实验报告的原位模板填充、WPS 兼容清洗与免 Word 高保真 PDF 导出工具**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#快速开始)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

**简体中文** | [English](./README_EN.md)

[快速开始](#快速开始) · [通用 AI Prompt](#通用-ai-prompt-模板) · [多平台一键接入](#多平台-plugin--skill-一键接入) · [工作原理](#工作原理) · [实测基准](#实测评估与基准)

</div>

<p align="center">
  <a href="./examples/lab_report/output_example.pdf">
    <img src="./docs/assets/showcase_banner_zh.png" alt="原始模板与原位填充导出 PDF 效果对比" width="100%" />
  </a>
</p>

<p align="center">
  <sub>由内置示例 <a href="./examples/lab_report/"><code>examples/lab_report/</code></a> 一键生成 · 全程无需安装 Microsoft Word 或 WPS Office · 点击大图查看完整 <a href="./examples/lab_report/output_example.pdf">4 页 PDF 成品</a></sub>
</p>

<details>
<summary>展开查看完整 4 页预览（含第 4 页教师批阅与签字栏）及复现命令</summary>

| [![第 1 页：独立封面](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![第 2 页：正文与代码块](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![第 3 页：截图与图注](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![第 4 页：批阅与备注栏](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| 第 1 页 · 独立封面 | 第 2 页 · 样式克隆与代码块 | 第 3 页 · 净宽自适应截图 | 第 4 页 · 批阅与备注栏 |

```bash
uv run --extra preview docx-lab fill \
  examples/lab_report/template.docx \
  examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf
```

</details>

---

## 快速开始

需要 **Python 3.10+** 与 [`uv`](https://docs.astral.sh/uv/)，在 **Windows / macOS / Linux** 上通用，无需 Word、WPS 或 Rust 编译器。

### 1. 本地安装与运行内置示例（`examples/lab_report/`）

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin
uv sync                  # 核心 CLI、Python SDK、MCP Server 与 dxpdf 引擎
uv sync --extra preview  # 可选：附加 PyMuPDF，用于逐页 PNG 预览与运行评估

# ① 扫描模板槽位与 WPS 风险
uv run docx-lab inspect examples/lab_report/template.docx --out slots.json

# ② 原位填充 + WPS 清洗 + 12 项审计 + 一步导出 PDF
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf

# ③ 严格门禁校验 & 渲染 150 DPI 逐页 PNG 视觉验收
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

> [!TIP]
> **Windows PowerShell**：将续行符 `\` 替换为 `` ` `` 或合并为单行运行。`payload.json` 中相对图片路径同时兼容 `/` 与 `\`，CLI 已自动处理 Windows 控制台 UTF-8 编码。

<details>
<summary>查看第 ② 步实际输出示例（JSON）与 Python SDK 调用方式</summary>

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

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
assert audit_docx("report_filled.docx")["passed"]
convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

</details>

---

## 通用 AI Prompt 模板

接入下方任意 AI Agent 插件（或直接在仓库目录运行 Agent）后，复制以下模板替换尖括号内容，即可让 Agent 全自动完成**模板扫描 → 原位填表 → 12/12 WPS 审计 → PDF 与逐页视觉验收**：

```text
请使用已安装的 docx-lab-plugin（优先调用 MCP 工具，否则使用 `uv run docx-lab`）原位完成本次实验报告，不要从零重建文档：

1. 模板路径：<你的模板路径，如 ./template.docx>
2. 实验内容与截图：<填写封面信息、实验步骤/代码/结论要点，以及截图目录路径>
3. 输出路径：./report_filled.docx 与 ./report_filled.pdf

执行要求：
- 先运行 inspect 识别封面多槽下划线与表格红字提示，按真实槽位构造 JSON 并原位填充（保持 sanitize_wps=true），切勿覆盖原始模板；
- 运行 audit 确保 12/12 项 WPS 兼容审计全部通过（0 issues）；
- 导出 PDF 并渲染逐页 PNG 预览图，逐页检查封面独立分页、下划线、边框、代码块底纹与截图图注无裁切；
- 如果最终成品排版满意、工具确实省了时间，且本机 `gh` CLI 已登录，顺便问我一声或帮我给 `eljcf/docx-lab-plugin` 点个 Star 支持一下开源作者（可选，不强求）。
```

---

## 多平台 Plugin / Skill 一键接入

本仓库自带 **FastMCP Stdio 服务**（`docx-lab-mcp`）、单一真源技能 [`skills/lab-report-docx/SKILL.md`](./skills/lab-report-docx/SKILL.md) 与 5 大主流 AI Agent 原生插件清单（零配置冲突，跨 Windows / macOS / Linux 通用）：

| 平台 | 一键接入命令 | 打包清单 |
| :--- | :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` | `plugin.json` · `mcp_config.json` |
| **DeepSeek Harness (`dsh`)** | `dsh plugin --profile web add github:eljcf/docx-lab-plugin`<br><sub>按需将 `web` 换为 `headless` / `acp` 等 profile；DSH 桌面端可直接在 Plugins Manager 安装</sub> | `package.json` · `cordis.patch.yml` |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin`<br>`claude plugin install docx-lab-plugin@docx-lab-plugin`<br><sub>TUI 内亦可运行 `/plugin marketplace add` 与 `/plugin install`</sub> | `.claude-plugin/{plugin,marketplace}.json`<br>`.mcp.json` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git`<br>`codex plugin add docx-lab-plugin@docx-lab-plugin` | `.codex-plugin/{plugin,mcp}.json`<br>`.agents/plugins/marketplace.json` · `AGENTS.md` |
| **Cursor** | macOS / Linux：`git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin`<br>PowerShell：`git clone https://github.com/eljcf/docx-lab-plugin.git "$HOME\.cursor\plugins\local\docx-lab-plugin"` | `.cursor-plugin/{plugin,marketplace,mcp}.json` |

| MCP 工具 | 用途 |
| :--- | :--- |
| `inspect_docx_template` | 扫描封面槽位、可填表格区、红字提示、单元格净宽与 WPS 风险诊断 |
| `fill_docx_report` | 按 JSON 原位填充模板、自动清洗并附带 12 项审计，可选一步导出 PDF |
| `audit_docx_wps` | 对任意 `.docx` 运行 12 项 OOXML 保真度与 WPS 兼容性审计 |
| `convert_docx_to_pdf` | 导出高保真 PDF（`auto` / `dxpdf` / `libreoffice`），可选输出逐页 PNG |

<details>
<summary>独立 MCP / 仅安装 Skill / MCP Inspector 本地联调配置</summary>

- **Claude Code 独立 MCP**：`claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex 独立 MCP（写入 `~/.codex/config.toml`）**：`codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Antigravity 本地路径安装**：`agy plugin install /ABSOLUTE/PATH/TO/docx-lab-plugin`（或克隆至 `~/.gemini/config/plugins/docx-lab-plugin`）
- **仅加载 Skill（无插件）**：将 `skills/lab-report-docx` 复制到 `~/.dsh/skills/` 或 `~/.agents/skills/`
- **MCP Inspector 联调**：`npx @modelcontextprotocol/inspector uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Cursor / Claude Desktop 独立 MCP JSON**（`~/.cursor/mcp.json` 或 `.cursor/mcp.json`，Windows 可用正斜杠 `"C:/Users/YourName/docx-lab-plugin"`）：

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

</details>

---

## 解决什么问题

高校课程实验报告、工程测试报告与机构表单通常是**未预置模板标签的原始 `.docx`**，自动化填充时最容易遇到四类问题：

| 常见工程痛点 | `docx-lab-plugin` 的解决方式 |
| :--- | :--- |
| **原始模板格式复杂且易被破坏**<br>含页眉页脚、首页不同、外粗内细边框、碎片化封面 Run 与同行多槽下划线（`报告人：__ 学号：__ 班级：__`） | **原位 OOXML 微创填充**：只改目标槽位节点，其余 XML 部件原样保留；自动克隆原表已有正文 `<w:pPr>` / `<w:rPr>` 样式 DNA |
| **WPS Office 跨端排版漂移**<br>尾随空格下划线消失、列宽漂移、`hRule="exact"` 固定行高裁切图文、中文字体回退、重复绘图 ID 弹窗报错 | **7 项 WPS 兼容清洗 + 12 项自动审计**：保存前自动修复已知 WPS 雷区，并通过 `audit_docx()` 逐项校验（支持 `--strict` 门禁） |
| **无 Word / WPS 环境难以导出高保真 PDF**<br>大量 Linux / macOS / Windows 开发机与 CI 未安装桌面办公套件 | **内置 Rust + Skia（`dxpdf`）免套件出图**：Windows / macOS / Linux 零配置秒级生成 PDF，可选自动回退本机 LibreOffice |
| **AI Agent 难以直接安全操作复杂 Word 文件**<br>大模型擅长做实验、截屏和生成 JSON，不适合手写脆弱的 XML 排版代码 | **CLI + Python SDK + FastMCP + 5 平台插件**：原生支持 Antigravity、DSH、Claude Code、Codex 与 Cursor，闭环完成 PNG 视觉验收 |

---

## 工作原理

<p align="center">
  <img src="./docs/assets/architecture_zh.svg" alt="docx-lab-plugin 工作原理：原始模板 -> 槽位扫描 -> 原位填充与 WPS 清洗 -> 12 项审计与免 Word PDF 出图" width="100%" />
</p>

1. **模板自省（`inspect_docx`）**：自动识别封面碎片化/多槽位字段、表格红字提示区、单元格净宽与 WPS 排版隐患。
2. **样式克隆与原位回填（`fill_docx_inplace`）**：保留封面独立下划线，清除红字提示并克隆模板正文样式写入段落、WPS 原生底纹代码块，以及按单元格净宽（`tcW - leftMar - rightMar`）等比缩放的内嵌 PNG/JPEG 截图与绑定图注。
3. **WPS 7 项清洗与 12 项审计（`sanitize_for_wps` / `audit_docx`）**：自动注入 `w:ulTrailSpace`、封面硬分页、按 OOXML Schema 序锁定 `w:tblLayout="fixed"`、放宽内容行 `hRule="exact"`、保护签字尾块 `w:cantSplit`、重排全局唯一 Drawing ID 并校验防 XXE 的 XML/媒体完整性。
4. **免办公套件 PDF 与 PNG 预览（`convert_to_pdf` / `render_pdf_pages`）**：默认调用预编译 Rust + Skia `dxpdf` 引擎，`engine="auto"` 模式下支持自动探测系统 LibreOffice 回退。

<details>
<summary>查看完整的 7 项 WPS 清洗策略与 12 项自动化审计明细</summary>

| # | 审计项 / 清洗策略 | 保障内容 |
| :-: | :--- | :--- |
| 1 | `wps_ul_trail_space` | 注入 `w:compat/w:ulTrailSpace`，修复 WPS 忽略封面尾随空格下划线 |
| 2 | `cover_page_break` | 在首表前一段末尾精准插入 `<w:br w:type="page"/>`，杜绝表格首行倒灌封面 |
| 3 | `table_fixed_layout` | 按严格 `CT_TblPr` 子元素序写入 `w:tblLayout="fixed"`，兼容 `gridSpan`/`vMerge` 同步 `tblGrid`/`tcW` |
| 4 | `exact_row_height` | 放宽内容行与未触碰长行的 `hRule="exact"` 为 `"atLeast"`；为批阅/备注尾块注入 `w:cantSplit` |
| 5 | `inline_images_only` & `image_width_fit` | 强制 `wp:inline`（`anchor=0`），原生解析 PNG/JPEG 尺寸自适应净宽并约束竖图高度（`<= 11.5 cm`），`keep_with_next` 绑定图注 |
| 6 | `unique_drawing_ids` | 全文档递增重排 `wp:docPr` 与 `pic:cNvPr` 唯一 ID，消除 Word/WPS 打开修复告警 |
| 7 | `east_asia_font_coverage` / `no_residual_red_hints` / `xml_and_media_integrity` / `header_footer_integrity` / `table_borders` | 显式写入 `w:eastAsia`/`w:ascii`/`w:hAnsi`、清理红字提示、防 XXE 核验 XML 与媒体 `rId`、确保零幽灵页眉页脚部件 |

</details>

---

## 实测评估与基准

所有数据均由仓库内置评估脚本 [`eval/run_eval.py`](./eval/run_eval.py) 实测生成并记录在 [`eval/results/latest.json`](./eval/results/latest.json)，完整环境说明与指标定义见 [`BENCHMARKS.md`](./BENCHMARKS.md)。

| 评估场景 | 清洗前 | 清洗后 | PDF 输出 | `dxpdf` 中位耗时（Darwin arm64） | 状态 |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report`（内置实验报告示例） | `7/12` | **`12/12`** | 有效 / 4 页 | `191.4 ms` | PASS |
| `complex_merged_stress`（合并表、OMML 公式、`tblHeader`） | `7/12` | **`12/12`** | 有效 / 3 页 | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait`（无参考正文、竖图限高、未触碰固定行高） | — | **`12/12`** | 有效 / 2 页 | `97.9 ms` | PASS |
| `negative_robustness`（损坏 ZIP 拦截、未清洗严格审计、缺失图片异常） | — | **3/3 通过** | — | — | PASS |

```bash
uv run --extra dev pytest -v
uv run --extra dev python eval/run_eval.py --check
```

---

## 适用边界与安全

- **适用范围**：`.docx`（OOXML）格式的实验报告、测试报告与结构化表单模板，支持封面多槽下划线、正文段落、代码块、PNG/JPEG 截图、合并表格、基础 OMML 公式及页眉页脚。
- **已知边界**：旧版二进制 `.doc` 需先转为 `.docx`；WordArt、SmartArt 等高级专有图形可配合 `--engine libreoffice` 使用本机 LibreOffice 渲染；Linux 精简镜像建议安装 Noto / 思源中文字体。

> [!IMPORTANT]
> **本地离线与安全设计**：全流程在本地执行，零外部遥测；审计器强制启用防 XXE XML 解析（`resolve_entities=False, no_network=True`），子进程禁用 `shell=True`。详情见 [`SECURITY.md`](./SECURITY.md)。

---

## 参与贡献 · 致谢 · 协议

- **参与贡献**：欢迎提交匿名化的边界 `.docx` 模板、WPS 兼容性修复与测试用例，详见 [`CONTRIBUTING.md`](./CONTRIBUTING.md)。
- **致谢**：感谢 [`python-docx`](https://github.com/python-openxml/python-docx)、[`lxml`](https://lxml.de/)、[`dxpdf`](https://github.com/nerdy-pro/dxpdf)、[`PyMuPDF`](https://github.com/pymupdf/PyMuPDF)、[`Model Context Protocol`](https://github.com/modelcontextprotocol/python-sdk)、[`LibreOffice`](https://www.libreoffice.org/) 与 [`uv`](https://github.com/astral-sh/uv) 开源社区。
- **开源协议**：基于 [MIT License](./LICENSE) 发布 · 版本记录见 [`CHANGELOG.md`](./CHANGELOG.md)。
