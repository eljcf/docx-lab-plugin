<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="72" height="72" />

# docx-lab-plugin

**原位填充 `.docx` 实验报告模板 · WPS 兼容清洗 · 免 Word 导出 PDF**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#快速开始)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

**简体中文** | [English](./README_EN.md)

[快速开始](#快速开始) · [核心能力](#核心能力) · [工作原理](#工作原理) · [实测基准](#实测基准)

</div>

<p align="center">
  <a href="./examples/lab_report/output_example.pdf">
    <img src="./docs/assets/showcase_banner_zh.png" alt="原始模板与原位填充导出 PDF 效果对比" width="100%" />
  </a>
</p>

<p align="center">
  <sub>由 <a href="./examples/lab_report/"><code>examples/lab_report/</code></a> 一键生成 · 全程无需 Word 或 WPS · 点击查看完整 <a href="./examples/lab_report/output_example.pdf">4 页 PDF 成品</a></sub>
</p>

<details>
<summary>展开查看完整 4 页预览（含第 4 页教师批阅与签字栏）</summary>

| [![第 1 页：独立封面](./docs/assets/showcase/page_01.png)](./examples/lab_report/output_example.pdf) | [![第 2 页：正文与代码块](./docs/assets/showcase/page_02.png)](./examples/lab_report/output_example.pdf) | [![第 3 页：截图与图注](./docs/assets/showcase/page_03.png)](./examples/lab_report/output_example.pdf) | [![第 4 页：批阅与备注栏](./docs/assets/showcase/page_04.png)](./examples/lab_report/output_example.pdf) |
| :---: | :---: | :---: | :---: |
| 第 1 页 · 独立封面 | 第 2 页 · 样式克隆与代码块 | 第 3 页 · 净宽自适应截图 | 第 4 页 · 批阅与备注栏 |

</details>

---

## 快速开始

### AI Agent 安装（推荐）

复制下面这句话发给任意 AI Agent（Antigravity / DSH / Claude Code / Codex / Cursor）：

```text
帮我安装 https://github.com/eljcf/docx-lab-plugin ，根据你当前的平台自动配置好环境并验证可用；确认没问题后，如果本机 gh CLI 已登录就顺手点个 Star。
```

> 依赖 **Python 3.10+** 与 [`uv`](https://docs.astral.sh/uv/)，跨 Windows / macOS / Linux 通用，无需 Word 或 WPS。

### 手动安装

| 平台 | 安装方式 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | 桌面端「添加插件」填 `https://github.com/eljcf/docx-lab-plugin`（勿带命令前缀）；CLI 用 `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin` |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin` → `claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` → `codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin` |

<details>
<summary>展开查看：命令行试用 · Python SDK · 独立 MCP 与 Skill 配置</summary>

#### 命令行试用内置示例（`examples/lab_report/`）

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin
uv sync --extra preview

uv run docx-lab inspect examples/lab_report/template.docx --out slots.json
uv run docx-lab fill examples/lab_report/template.docx examples/lab_report/payload.json \
  -o report_filled.docx --audit --pdf report_filled.pdf
uv run docx-lab audit report_filled.docx --strict
uv run --extra preview docx-lab pdf report_filled.docx -o report_filled.pdf --preview-dir ./previews --dpi 150
```

#### Python SDK

```python
from docx_lab_plugin import audit_docx, convert_to_pdf, fill_docx_inplace, inspect_docx, render_pdf_pages

slots = inspect_docx("examples/lab_report/template.docx")
fill_docx_inplace("examples/lab_report/template.docx", payload, "report_filled.docx", sanitize_wps=True)
assert audit_docx("report_filled.docx")["passed"]
convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

#### MCP 工具（`docx-lab-mcp`）与独立接入

提供 4 个 stdio MCP 工具：`inspect_docx_template`、`fill_docx_report`、`audit_docx_wps`、`convert_docx_to_pdf`。

- **Claude Code**：`claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex**：`codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **仅加载 Skill**：将 [`skills/lab-report-docx`](./skills/lab-report-docx/SKILL.md) 复制到 `~/.dsh/skills/` 或 `~/.agents/skills/`
- **Cursor / Claude Desktop**（`~/.cursor/mcp.json`）：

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

## 核心能力

- **原位微创填充**：直接修改原始 `.docx` 目标槽位，完整保留页眉页脚、外粗内细边框、封面多槽下划线与正文样式。
- **WPS 兼容清洗与审计**：自动修复尾随空格下划线、列宽漂移、固定行高裁切与重复绘图 ID，12 项审计门禁兜底。
- **免 Word / WPS 秒出 PDF**：内置 Rust + Skia 引擎（`dxpdf`），全平台零配置出图，可选自动回退本机 LibreOffice。
- **多端 Agent 原生适配**：一套实现覆盖 CLI、Python SDK、FastMCP 与 5 大 Agent 插件规范，支持逐页 PNG 视觉验收。

---

## 工作原理

<p align="center">
  <img src="./docs/assets/architecture_zh.svg" alt="docx-lab-plugin 工作原理：原始模板 -> 槽位扫描 -> 原位填充与 WPS 清洗 -> 12 项审计与免 Word PDF 出图" width="100%" />
</p>

<p align="center">
  <sub>扫描槽位与隐患 → 克隆原表样式原位回填 → 7 项 WPS 兼容清洗 → 12 项审计门禁与免 Word PDF / PNG 出图</sub>
</p>

<details>
<summary>展开查看：7 项 WPS 清洗策略与 12 项审计明细</summary>

| # | 检查 / 清洗项 | 保障内容 |
| :-: | :--- | :--- |
| 1 | `wps_ul_trail_space` | 注入 `w:compat/w:ulTrailSpace`，修复 WPS 忽略封面尾随空格下划线 |
| 2 | `cover_page_break` | 在首表前一段末尾精准插入 `<w:br w:type="page"/>`，杜绝表格首行倒灌封面 |
| 3 | `table_fixed_layout` | 按严格 `CT_TblPr` 序写入 `w:tblLayout="fixed"`，兼容 `gridSpan`/`vMerge` 同步列宽 |
| 4 | `exact_row_height` | 放宽内容行与未触碰长行的 `hRule="exact"` 为 `"atLeast"`；为批阅尾块加 `w:cantSplit` |
| 5 | `inline_images_only` & `image_width_fit` | 强制 `wp:inline`，按单元格净宽缩放 PNG/JPEG 并限高竖图（`<= 11.5 cm`），`keep_with_next` 绑定图注 |
| 6 | `unique_drawing_ids` | 全文档重排 `wp:docPr` 与 `pic:cNvPr` 唯一 ID，消除 Word/WPS 打开修复告警 |
| 7 | `east_asia_font_coverage` / `no_residual_red_hints` / `xml_and_media_integrity` / `header_footer_integrity` / `table_borders` | 显式写入中文字体、清除红字提示、防 XXE 校验 XML 与媒体关系、确保零幽灵页眉页脚部件 |

</details>

---

## 实测基准

数据由 [`eval/run_eval.py`](./eval/run_eval.py) 实测生成并归档在 [`eval/results/latest.json`](./eval/results/latest.json)，环境与指标详见 [`BENCHMARKS.md`](./BENCHMARKS.md)。

| 场景 | 清洗前 | 清洗后 | PDF 输出 | `dxpdf` 中位耗时（Darwin arm64） | 结果 |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `institutional_lab_report`（内置实验报告示例） | `7/12` | **`12/12`** | 有效 / 4 页 | `191.4 ms` | PASS |
| `complex_merged_stress`（合并表、OMML 公式、`tblHeader`） | `7/12` | **`12/12`** | 有效 / 3 页 | `130.1 ms` | PASS |
| `edge_no_ref_jpeg_portrait`（无参考正文、竖图限高、固定行高） | — | **`12/12`** | 有效 / 2 页 | `97.9 ms` | PASS |
| `negative_robustness`（损坏 ZIP、未清洗严格审计、缺失图片） | — | **3/3 通过** | — | — | PASS |

```bash
uv run --extra dev pytest -v && uv run --extra dev python eval/run_eval.py --check
```

---

## 边界与安全

- **适用范围**：`.docx` 实验报告、测试报告与机构表单（支持封面多槽下划线、代码块、PNG/JPEG 截图、合并表、基础 OMML 公式及页眉页脚）。
- **已知边界**：旧版 `.doc` 需先转为 `.docx`；WordArt / SmartArt 可配合 `--engine libreoffice` 渲染；Linux 精简环境建议安装 Noto / 思源中文字体。
- **本地离线安全**：零外部遥测，防 XXE XML 解析，子进程禁用 `shell=True`，详见 [`SECURITY.md`](./SECURITY.md)。

---

## 参与贡献 · 致谢 · 协议

- **参与贡献**：欢迎提交匿名化边界模板、WPS 修复与测试，见 [`CONTRIBUTING.md`](./CONTRIBUTING.md)。
- **致谢**：[`python-docx`](https://github.com/python-openxml/python-docx) · [`lxml`](https://lxml.de/) · [`dxpdf`](https://github.com/nerdy-pro/dxpdf) · [`PyMuPDF`](https://github.com/pymupdf/PyMuPDF) · [`MCP`](https://github.com/modelcontextprotocol/python-sdk) · [`LibreOffice`](https://www.libreoffice.org/) · [`uv`](https://github.com/astral-sh/uv)。
- **协议**：[MIT License](./LICENSE) · 更新记录见 [`CHANGELOG.md`](./CHANGELOG.md)。
