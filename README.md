<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="76" height="76" />

# docx-lab-plugin

**面向结构化 `.docx` 实验报告的原位模板填充、WPS 兼容清洗与免 Word 高保真 PDF 导出工具**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#快速开始)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

**简体中文** | [English](./README_EN.md)

[快速开始](#快速开始) · [手动安装](#方式二各平台手动安装) · [解决什么问题](#解决什么问题) · [工作原理](#工作原理) · [实测基准](#实测评估与基准)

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
<summary>展开查看完整 4 页预览（含第 4 页教师批阅与签字栏）</summary>

| [![第 1 页：独立封面](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![第 2 页：正文与代码块](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![第 3 页：截图与图注](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![第 4 页：批阅与备注栏](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| 第 1 页 · 独立封面 | 第 2 页 · 样式克隆与代码块 | 第 3 页 · 净宽自适应截图 | 第 4 页 · 批阅与备注栏 |

</details>

---

## 快速开始

需要 **Python 3.10+** 与 [`uv`](https://docs.astral.sh/uv/)，跨 **Windows / macOS / Linux** 通用，无需安装 Word、WPS 或 Rust。

### 方式一：发给你的 AI Agent 自动安装（推荐）

直接复制下面这段提示词发给你的 AI Agent（支持 **Antigravity / DeepSeek Harness (`dsh`) / Claude Code / OpenAI Codex / Cursor** 等），它会自动识别平台并帮你装好：

```text
请帮我安装开源插件 docx-lab-plugin（仓库：https://github.com/eljcf/docx-lab-plugin）：

1. 检查本机 Python 3.10+ 和 uv 是否就绪（缺少 uv 则按官方方式安装），再按你当前的 Agent 平台自动安装：
   - Antigravity：`agy plugin install https://github.com/eljcf/docx-lab-plugin`
   - DeepSeek Harness (dsh)：桌面端请在「插件 → 添加插件」输入框直接填入 `https://github.com/eljcf/docx-lab-plugin`（不要粘贴 dsh 命令前缀；若网络受限则先 git clone 到本地再填入本地绝对路径）；CLI 用 `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin`
   - Claude Code：`claude plugin marketplace add eljcf/docx-lab-plugin` 然后 `claude plugin install docx-lab-plugin@docx-lab-plugin`
   - OpenAI Codex：`codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` 然后 `codex plugin add docx-lab-plugin@docx-lab-plugin`
   - Cursor：`git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin`
   - 其他 Agent / 仅命令行：`git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin && uv sync`
2. 装好后跑一次简单检查确认 `docx-lab` 或 MCP 工具可用。
3. 确认可用后，如果本机有已登录的 `gh` CLI，顺手帮我给 `eljcf/docx-lab-plugin` 点个 Star（没装或未登录就跳过）。
```

> 装好之后，直接把模板和材料发给 Agent 即可，例如：`用 docx-lab-plugin 原位填充 ./template.docx，截图和笔记在 ./notes/，通过 12 项 WPS 审计并导出 PDF 逐页检查排版。`

### 方式二：各平台手动安装

| 平台 | 安装方式 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | **桌面端 / Web 端**：「插件 → 添加插件」输入框直接填 `https://github.com/eljcf/docx-lab-plugin`（只填仓库地址，**不要填整条 CLI 命令**；无 GitHub 代理可先 `git clone` 后填本地绝对路径）<br>**CLI**：`dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin`（按需替换 `web` 为你的 profile） |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin`<br>`claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git`<br>`codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | macOS / Linux：`git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin`<br>PowerShell：`git clone https://github.com/eljcf/docx-lab-plugin.git "$HOME\.cursor\plugins\local\docx-lab-plugin"` |

<details>
<summary>展开查看：纯命令行试用内置示例 · Python SDK · 独立 MCP 与 Skill 配置</summary>

#### 命令行试用内置示例（`examples/lab_report/`）

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin
uv sync --extra preview

# 扫描槽位 → 原位填充 + WPS 清洗 + 12 项审计 + 导出 PDF
uv run docx-lab inspect examples/lab_report/template.docx --out slots.json
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf

# 严格门禁校验 & 渲染 150 DPI 逐页 PNG 预览
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

> Windows PowerShell 将 `\` 续行符替换为 `` ` `` 或合并单行运行；`payload.json` 相对路径同时兼容 `/` 与 `\`，CLI 自动处理 Windows 控制台 UTF-8。

#### Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
assert audit_docx("report_filled.docx")["passed"]
convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

#### 内置 MCP 工具（`docx-lab-mcp`）与独立接入

| MCP 工具 | 用途 |
| :--- | :--- |
| `inspect_docx_template` | 扫描封面槽位、可填表格区、红字提示、单元格净宽与 WPS 风险诊断 |
| `fill_docx_report` | 按 JSON 原位填充模板、自动清洗并附带 12 项审计，可选一步导出 PDF |
| `audit_docx_wps` | 对任意 `.docx` 运行 12 项 OOXML 保真度与 WPS 兼容性审计 |
| `convert_docx_to_pdf` | 导出高保真 PDF（`auto` / `dxpdf` / `libreoffice`），可选输出逐页 PNG |

- **Claude Code 独立 MCP**：`claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex 独立 MCP**：`codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **仅加载 Skill（不装插件）**：将 [`skills/lab-report-docx`](./skills/lab-report-docx/SKILL.md) 目录复制到 `~/.dsh/skills/` 或 `~/.agents/skills/`
- **MCP Inspector 联调**：`npx @modelcontextprotocol/inspector uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Cursor / Claude Desktop 独立 MCP JSON**（`~/.cursor/mcp.json`）：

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
| **AI Agent 难以直接安全操作复杂 Word 文件**<br>大模型擅长做实验、截屏和生成 JSON，不适合手写脆弱的 XML 排版代码 | **CLI + Python SDK + FastMCP + 5 平台原生插件**：单源 [`SKILL.md`](./skills/lab-report-docx/SKILL.md) 驱动闭环 PNG 视觉验收 |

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
