# docx-lab-plugin

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-10B981.svg)](./LICENSE)
[![WPS Office Safe](https://img.shields.io/badge/WPS%20Office-7--Point%20Sanitized-F97316.svg)](#wps-office-7-point-compatibility-checklist)
[![PDF Engine: Rust dxpdf](https://img.shields.io/badge/PDF%20Engine-Rust%20dxpdf-DEA584.svg)](#为什么原位-ooxml--rust-dxpdf-完胜-pandoc-与从头重建)
[![MCP Ready](https://img.shields.io/badge/MCP-FastMCP%20Stdio-6366F1.svg)](#mcp--ai-agent-插件集成)

**原位无损 OOXML 实验报告模板填充、WPS Office 深度兼容清洗与免 Word 高保真 PDF 渲染工具包**（CLI + Python SDK + MCP Server + Antigravity Plugin）。

专为高校课程实验报告、工程测试报告与结构化 Word（`.docx`）表格模板打造：直接基于原模板 XML 树进行原位补丁式填充，100% 保留页眉页脚、首页不同、粗外框细内框、封面多槽下划线与教师批阅栏，自动执行 **7 项 WPS Office 兼容性清洗** 与 **12 项底层 OOXML 审计**，并通过内置 **Rust + Skia (`dxpdf`)** 引擎在 Windows / macOS / Linux 上无需安装 Microsoft Word 或 WPS 即可一键输出高保真 PDF 与逐页 PNG 预览图。

---

## 架构概览 / Architecture

```mermaid
flowchart LR
    T["原始模板 (.docx)"] --> I["1. Inspector\n扫描封面槽位 / 表格红字提示 / WPS 风险"]
    I --> P["2. AI Agent / JSON Payload\ncover_fields + sections + keep_together"]
    P --> F["3. In-Place OOXML Patcher\n克隆样式 DNA / 保留下划线 / 内嵌缩略图与代码块"]
    F --> S["4. WPS 7-Point Sanitizer\nulTrailSpace / 硬分页 / fixed 网格 / 防截断 / 唯一 ID"]
    S --> A["5. 12-Point OOXML Auditor\nZIP+XML 全项体检 (12/12 PASS)"]
    A --> C["6. PDF Converter\nRust+Skia dxpdf (主引擎) / LibreOffice (自动回退)"]
    C --> V["高保真 PDF + PyMuPDF 逐页 PNG 视觉验收"]
```

---

## 为什么原位 OOXML + Rust `dxpdf` 完胜 Pandoc 与从头重建

| 维度 | Pandoc / Markdown 转 DOCX | Python 从头新建 `Document()` | **`docx-lab-plugin` 原位 OOXML + `dxpdf`** |
| :--- | :--- | :--- | :--- |
| **原模板页眉 / 页脚 / 页码 / 首页不同** | 丢失或需繁琐参考模板 | 需手工重绘，极易偏移 | **100% 原样保留** |
| **表格粗外框 / 细内框 / 单元格边距** | 退化为默认细线 | 样式漂移 (`DRIFT`) | **逐像素保真 (`EXACT`)** |
| **封面多槽下划线 (`报告人/学号/班级`)** | 无法表达 | 常破坏独立下划线 run | **精准替换各槽位并保留独立下划线** |
| **WPS Office 兼容性** | 经常列宽漂移、空格下划线消失 | 常遗漏 `tblLayout=fixed` / `ulTrailSpace` / 唯一 ID | **内置 7 项 WPS 深度清洗 + 12 项自动审计** |
| **免 Word / WPS 生成高保真 PDF** | 依赖 LaTeX / Typst（样式与学校模板完全不同） | 无法直接转 PDF | **内置 Rust+Skia `dxpdf`，跨平台秒级出图，支持 LibreOffice 自动回退** |
| **AI Agent 自动化闭环** | 缺乏模板槽位自省 | 无结构化协议 | **原生 CLI + FastMCP Server + Antigravity Skill** |

---

## 快速开始 / Quickstart (Windows & macOS & Linux)

项目使用 [`uv`](https://docs.astral.sh/uv/) 进行跨平台依赖管理，支持 **Python 3.10+**。

### 1. 安装环境

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin

# 安装核心依赖（含 python-docx, lxml, dxpdf, mcp）
uv sync

# 如需渲染 PDF 逐页 PNG 预览图，附加 preview 扩展（含 PyMuPDF）
uv sync --extra preview
```

### 2. CLI 四步工作流

以下命令在 **macOS / Linux (zsh/bash)** 与 **Windows (PowerShell)** 中完全一致（CLI 已内置 Windows GBK/UTF-8 控制台安全配置，不会因中文输出崩溃）：

#### (1) 扫描模板槽位与 WPS 风险 (`inspect`)

```bash
uv run docx-lab inspect template.docx --out slots.json
```

#### (2) 准备结构化填充 Payload (`payload.json`)

```json
{
  "cover_fields": {
    "专业": "计算机科学与技术",
    "报告人": "张三",
    "学号": "20230001",
    "班级": "计科2301",
    "实验时间": "2026年5月10日",
    "实验报告提交时间": "2026年5月12日"
  },
  "sections": {
    "实验步骤与结果": [
      { "type": "subheading", "text": "1. 配置防火墙拦截策略" },
      { "type": "paragraph", "text": "启用 ufw 并阻断 TCP 21 端口后，验证客户端 FTP 连接被拒绝。" },
      { "type": "code", "text": "sudo ufw enable\nsudo ufw deny 21/tcp\nsudo ufw status numbered" },
      {
        "type": "image",
        "path": "screenshots/ftp_block.png",
        "caption": "图 1 防火墙拦截 FTP 端口测试结果",
        "max_width_ratio": 0.92
      }
    ],
    "实验结论": [
      { "type": "paragraph", "text": "本次实验成功验证了防火墙策略在端口级与 ICMP 层的精确控制能力。" }
    ]
  },
  "keep_together_headings": ["指导教师批阅意见", "备注"]
}
```

#### (3) 原位填充 + WPS 清洗 + 自动审计 + 一步导出 PDF (`fill`)

```bash
# macOS / Linux
uv run docx-lab fill template.docx payload.json \
  -o report_filled.docx \
  --audit \
  --pdf report_filled.pdf \
  --engine auto

# Windows PowerShell
uv run docx-lab fill .\template.docx .\payload.json `
  -o .\report_filled.docx `
  --audit `
  --pdf .\report_filled.pdf `
  --engine auto
```

#### (4) 独立审计 (`audit`) 与 PDF / PNG 预览导出 (`pdf`)

```bash
# 严格模式审计（任意一项未通过返回退出码 1，适合 CI / 自动化门禁）
uv run docx-lab audit report_filled.docx --strict

# 将任意 .docx 转为 PDF 并输出 150 DPI 逐页 PNG 预览图
uv run --extra preview docx-lab pdf report_filled.docx \
  -o report_filled.pdf \
  --engine auto \
  --preview-dir ./previews \
  --dpi 150
```

> **提示**：`--engine` 支持 `auto`（默认优先 `dxpdf`，失败或缺失时自动回退系统 LibreOffice）、`dxpdf`（强制使用 Rust+Skia 引擎）和 `libreoffice`（自动探测 PATH 及 Windows/macOS 标准安装路径中的 `soffice`）。

---

## Python SDK 用法

```python
from docx_lab_plugin import (
    inspect_docx,
    fill_docx_inplace,
    audit_docx,
    convert_to_pdf,
    render_pdf_pages,
)

slots = inspect_docx("template.docx")
summary = fill_docx_inplace("template.docx", payload, "report_filled.docx", sanitize_wps=True)
audit = audit_docx("report_filled.docx")
assert audit["passed"], audit["issues"]

pdf_info = convert_to_pdf("report_filled.docx", "report_filled.pdf", engine="auto")
png_pages = render_pdf_pages("report_filled.pdf", "previews", dpi=150)
```

---

## MCP & AI Agent 插件集成

本仓库同时是一个标准的 **Antigravity Plugin Bundle**（包含 `plugin.json`、`mcp_config.json`、`skills/lab-report-docx/SKILL.md`、`assets/logo.svg`）以及通用的 **FastMCP Stdio Server**（入口命令 `docx-lab-mcp`）。

### 暴露的 4 个 MCP 工具

| MCP 工具名 | 功能说明 |
| :--- | :--- |
| `inspect_docx_template` | 扫描模板封面字段、表格区块、红字提示、单元格可用宽度与 WPS 风险诊断 |
| `fill_docx_report` | 按 JSON Payload 原位填充模板，默认开启 WPS 清洗并附带 12 项审计结果，可选一步导出 PDF |
| `audit_docx_wps` | 对任意 `.docx` 执行 12 项底层 OOXML 保真度与 WPS 兼容性审计 |
| `convert_docx_to_pdf` | 使用 `dxpdf` / LibreOffice 转出 PDF，并支持输出逐页 PNG 供 Agent 视觉复核 |

### 1. Antigravity Plugin（开箱即用）

将本仓库克隆或软链接到 Antigravity 插件目录（全局 `~/.gemini/config/plugins/docx-lab-plugin` 或工作区 `.agents/plugins/docx-lab-plugin`），Antigravity 会自动加载：
- `plugin.json`：插件元信息与 3 条快捷提示词
- `skills/lab-report-docx/SKILL.md`：4 步闭环实验报告生成与视觉验收工作流
- `mcp_config.json`：自动通过 `uv run --directory "${PLUGIN_DIR}" docx-lab-mcp` 启动 MCP 服务

> **Windows & macOS 注意事项**：确保 `uv` 已在系统 `PATH` 中（`uv --version` 可运行）。在未自动展开 `${PLUGIN_DIR}` 的客户端中，请将 `${PLUGIN_DIR}` 替换为本地仓库的绝对路径。

### 2. Cursor (`.cursor/mcp.json` 或 `~/.cursor/mcp.json`)

```json
{
  "mcpServers": {
    "docx-lab-plugin": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "/ABSOLUTE/PATH/TO/docx-lab-plugin",
        "docx-lab-mcp"
      ]
    }
  }
}
```

Windows 路径示例（JSON 中使用正斜杠或双反斜杠）：

```json
{
  "mcpServers": {
    "docx-lab-plugin": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "C:/Users/YourName/docx-lab-plugin",
        "docx-lab-mcp"
      ]
    }
  }
}
```

### 3. Claude Code (`.mcp.json` 或 CLI)

```bash
# macOS / Linux
claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp

# Windows PowerShell
claude mcp add docx-lab-plugin -- uv run --directory C:\Users\YourName\docx-lab-plugin docx-lab-mcp
```

---

## WPS Office 7-Point Compatibility Checklist

在中文实验报告场景中，原模板和常规 Python 脚本生成的 `.docx` 在 WPS Office 中极易出现错版。`docx-lab-plugin` 在保存前自动执行以下 **7 项核心清洗**，并通过 `audit_docx()` 进行 **12 项底层 XML 自动化核验**：

1. **封面尾随空格下划线保护 (`w:compat/w:ulTrailSpace`)**
   向 `word/settings.xml` 注入 `w:ulTrailSpace`，解决 WPS 忽略行尾空格下划线导致封面横线变短或断裂的问题。
2. **封面与正文硬分页隔离 (`<w:br w:type="page"/>`)**
   在首个正文表格前的最后一段精准注入硬分页符（不产生多余空白页），杜绝正文表格第一行倒灌回封面页。
3. **固定表格布局与网格严格同步 (`w:tblLayout="fixed"`)**
   按严格 OOXML `CT_TblPr` Schema 子元素顺序写入 `w:tblLayout w:type="fixed"`，同步 `tblW` / `tblGrid` / `tcW` 且完全兼容合并单元格（`gridSpan` / `vMerge`），杜绝 WPS 表格列宽漂移。
4. **动态内容行防截断 + 尾部批阅栏防撕裂 (`hRule` / `cantSplit`)**
   将动态填充行的 `hRule="exact"` 修正为 `"atLeast"` 并移除 `cantSplit`，避免长文本、代码和截图被 WPS 死高截断；同时为 `指导教师批阅意见`、`备注` 等紧凑尾部行添加 `w:cantSplit`，防止跨页撕裂。
5. **标题防孤立 + 内嵌图片等比缩放与图注绑定 (`wp:inline` + `keep_with_next`)**
   为表格内节标题设置 `keep_with_next=True` 杜绝页底孤立标题；图片严格采用 `wp:inline` 内嵌定位（禁用浮动 `wp:anchor`），自动按单元格内净宽（`tcW - leftMar - rightMar`）与高度上限等比缩放，并与居中图注强绑定防图文分离。
6. **全局唯一绘图节点 ID (`wp:docPr` / `pic:cNvPr`)**
   重新分配全局递增唯一 ID，彻底消除重复 ID 导致的 Word / WPS 打开报错“发现无法读取的内容”。
7. **显式中文字体声明 (`w:eastAsia`) 与原生代码块样式 (`w:shd` + `w:pBdr`)**
   克隆原模板正文样式 DNA（`<w:pPr>` / `<w:rPr>`），为全部新增/编辑文本显式写入 `w:eastAsia` / `w:ascii` / `w:hAnsi`；代码块使用 WPS 原生段落底纹与左边框配合安全内边距，避免 `dxpdf` 与 WPS 中文字与边框重叠。

---

## 开发与测试 / Development

```bash
# 安装测试与预览依赖
uv sync --extra dev

# 运行全套单元测试与端到端测试
uv run --extra dev pytest -v
```

CI 会在 **Ubuntu / macOS / Windows** 三平台矩阵上自动运行 `pytest` 与插件清单校验（详见 [`.github/workflows/ci.yml`](./.github/workflows/ci.yml)）。

---

## License

Released under the [MIT License](./LICENSE). Copyright (c) 2026 [eljcf](https://github.com/eljcf).
