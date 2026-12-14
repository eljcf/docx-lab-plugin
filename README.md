<div align="center">

<img src="assets/logo.svg" alt="docx-lab-plugin logo" width="72" height="72" />

# docx-lab-plugin

**保留原排版修改 `.docx` · 按需求直接新建 `.docx` · Word / WPS 打开零报错**

[![CI](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/eljcf/docx-lab-plugin/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/downloads/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-4B5563)](#安装为-agent-插件)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981)](./LICENSE)

**简体中文** | [English](./README_EN.md)

[能做什么](#能做什么) · [安装为 Agent 插件](#安装为-agent-插件) · [快速开始](#快速开始) · [操作与内容块速查](#操作与内容块速查) · [兼容性与边界](#兼容性与边界)

</div>

<p align="center">
  <img src="./docs/assets/architecture_zh.svg" alt="docx-lab-plugin 架构：读取文档结构 -> 保留原排版修改 / 按需求直接新建 -> Word 与 WPS 合规原子落盘" width="100%" />
</p>

---

## 能做什么

纯粹围绕 `.docx` 的**读、改、建**三件事设计——不含冗余验证门禁、不内置模板库、不捆绑 PDF / 截图依赖：

| 场景 | MCP 工具 | CLI 子命令 | Python SDK | 说明 |
| :--- | :--- | :--- | :--- | :--- |
| **读结构** | `inspect_docx_structure` | `docx-lab inspect` | `inspect_docx()` | 输出页面设置、默认字体、段落/标题/表格索引大纲，以及模板封面空位与待填栏目 |
| **改已有文档** | `edit_docx_file` | `docx-lab edit` | `edit_docx()` | 在保留原文档样式、页眉页脚与边框的前提下修改内容；新段落自动克隆周围正文排版 |
| **新建文档** | `create_docx_file` | `docx-lab create` | `create_docx()` | 按 JSON 直接生成符合中文排版习惯的标准 `.docx`（标题、列表、表格、插图、页码等） |

---

## 安装为 Agent 插件

> 依赖 **Python 3.10+** 与 [`uv`](https://docs.astral.sh/uv/)，跨 Windows / macOS / Linux 开箱即用，运行期无需本机安装 Word 或 WPS。

### 一句话交给 AI Agent 自动安装

```text
帮我安装 https://github.com/eljcf/docx-lab-plugin ，根据你当前的平台自动配置好插件或 MCP 服务。
```

### 一句话检查版本与更新

已安装旧版时，把下面这句话发给 AI Agent 即可自动比对本地版本与 GitHub 最新版本并升级：

```text
检查我本地安装的 docx-lab-plugin 版本（运行 docx-lab -V 或查看插件目录的 plugin.json），对比 https://github.com/eljcf/docx-lab-plugin 的最新版本号；如果本地版本落后，按当前平台方式帮我更新到最新版。
```

### 手动安装

| 平台 | 安装命令 |
| :--- | :--- |
| **Antigravity** | `agy plugin install https://github.com/eljcf/docx-lab-plugin` |
| **DeepSeek Harness (`dsh`)** | 桌面端填 `https://github.com/eljcf/docx-lab-plugin`；CLI 用 `dsh plugin --profile web add https://github.com/eljcf/docx-lab-plugin` |
| **Claude Code** | `claude plugin marketplace add eljcf/docx-lab-plugin` → `claude plugin install docx-lab-plugin@docx-lab-plugin` |
| **OpenAI Codex** | `codex plugin marketplace add https://github.com/eljcf/docx-lab-plugin.git` → `codex plugin add docx-lab-plugin@docx-lab-plugin` |
| **Cursor** | `git clone https://github.com/eljcf/docx-lab-plugin.git ~/.cursor/plugins/local/docx-lab-plugin` |

<details>
<summary>展开查看：独立接入 MCP Server 或仅复制 Skill</summary>

- **Claude Code MCP**：`claude mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **Codex MCP**：`codex mcp add docx-lab-plugin -- uv run --directory /ABSOLUTE/PATH/TO/docx-lab-plugin docx-lab-mcp`
- **仅加载 Skill**：将 [`skills/docx-lab`](./skills/docx-lab/SKILL.md) 复制到 `~/.agents/skills/` 或对应 Agent 的 skills 目录
- **通用 `mcp.json` 配置**：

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

## 快速开始

### CLI 命令行

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git && cd docx-lab-plugin
uv sync

# 1. 查看已有 .docx 的大纲索引与可填槽位
uv run docx-lab inspect examples/lab_report/template.docx

# 2. 基于原排版修改 / 填写已有 .docx
uv run docx-lab edit examples/lab_report/template.docx examples/lab_report/fill_ops.json -o report.docx

# 3. 根据 JSON 需求直接新建 .docx
uv run docx-lab create examples/create/spec.json -o summary.docx
```

### Python SDK

```python
from docx_lab_plugin import create_docx, edit_docx, inspect_docx

# 在保留原排版的前提下修改已有文档
info = inspect_docx("合同.docx")
edit_docx(
    "合同.docx",
    [
        {"op": "replace_text", "find": "2025年", "replace": "2026年"},
        {
            "op": "insert",
            "section_end": {"heading": "第三条"},
            "blocks": [{"type": "paragraph", "text": "补充约定：**双方按月对账**。"}],
        },
        {"op": "set_cell", "table": 0, "row": 1, "col": 2, "text": "已确认"},
    ],
    "合同_修改.docx",
)

# 直接从零创建一份新文档
create_docx(
    {
        "header": "项目周报",
        "page_numbers": "第 {PAGE} 页 / 共 {NUMPAGES} 页",
        "blocks": [
            {"type": "title", "text": "研发进度周报"},
            {"type": "heading", "text": "一、本周进展", "level": 1},
            {"type": "bullet_list", "items": ["完成核心接口改造", "通过兼容性回归测试"]},
            {"type": "table", "rows": [["模块", "状态"], ["编辑器", "已完成"], ["生成器", "已完成"]]},
        ],
    },
    "周报.docx",
)
```

---

## 操作与内容块速查

完整参数与 JSON 示例见 [`skills/docx-lab/SKILL.md`](./skills/docx-lab/SKILL.md)。

- **`edit` 支持的 8 类操作**（按顺序原子执行，任一步报错均不写入坏文件）：
  - `replace_text`：跨碎片 run 文本/正则替换并保留原格式，支持指定正文或页眉页脚（`scope`）
  - `insert`：在指定段落/表格前后（`after` / `before`）、章节末尾（`section_end`）或文档首尾（`at`）插入内容块
  - `replace_paragraph`：保留原样式改写单段文本，或替换为一组内容块
  - `delete`：删除单个段落/表格，或 `target` 至 `through` 的连续区间（自动保护分节符）
  - `set_cell` / `add_table_row` / `delete_table_row`：覆盖或追加单元格内容、克隆行样式增删表格行
  - `fill_form`：原位填写模板封面多槽下划线（自动平衡宽度）与表格栏目（自动清除红字提示并隔离封面分节）
- **`edit` 与 `create` 共用的 10 类内容块**：
  - `title` · `heading`（1–6 级） · `subheading` · `paragraph`（支持 `**加粗**` 及精细 `runs` 颜色/字号/上下标）
  - `bullet_list` · `numbered_list`（支持多级嵌套，自动写入标准 `numbering.xml`）
  - `table`（支持表头灰底、指定列宽 `col_widths_cm`、对齐与单元格合并 `merge`）
  - `image`（按容器净宽与页面高度自适应缩放，支持图注与防断页绑定） · `code`（边框底纹代码块） · `page_break`

---

## 兼容性与边界

- **Word & WPS 零报错设计**：
  - **只动改过的部分**：绝不批量篡改未触碰段落的继承字体、表格宽度或图形名称。
  - **严格 ECMA-376 元素序**：`w:pPr`、`w:rPr`、`w:tblPr`、`w:tcPr`、`w:trPr`、`w:sectPr`、`w:compat` 等节点全部按标准子元素顺序写入，新建文档标记 Word 2013+ 模式（`compatibilityMode=15`）。
  - **跨软件排版一致**：被修改的表格自动同步 `tblGrid` 与固定列宽并解除 `exact` 固定行高裁切；封面下划线补齐 `w:ulTrailSpace`；绘图 `wp:docPr` ID 自动消重。
- **使用边界**：
  - 仅处理标准 `.docx`；旧版二进制 `.doc` / `.wps`、`.docm` 或 Strict Open XML 需先另存为标准 `.docx`（传入时会给出明确提示）。
  - 图片支持 `PNG` / `JPEG` / `GIF` / `BMP` / `TIFF`（`WebP`、`SVG` 请先转换）。
  - 默认保护原文件不覆盖（覆盖需显式传 `overwrite=True` / `--overwrite`）；保存采用同目录临时文件原子替换。

---

## 开发与测试

```bash
uv sync --extra dev
uv run --extra dev pytest -q
```

安全策略见 [`SECURITY.md`](./SECURITY.md) · 贡献指南见 [`CONTRIBUTING.md`](./CONTRIBUTING.md) · 更新记录见 [`CHANGELOG.md`](./CHANGELOG.md) · [MIT License](./LICENSE)
