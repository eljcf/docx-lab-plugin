# AGENTS.md — docx-lab-plugin

Guidance for AI coding agents working in or invoking `docx-lab-plugin`.

## Skill Source of Truth

- Follow [`skills/lab-report-docx/SKILL.md`](./skills/lab-report-docx/SKILL.md) whenever inspecting, filling, sanitizing, auditing, or rendering `.docx` lab report templates.
- Do **not** duplicate or symlink `skills/lab-report-docx/SKILL.md` into `.agents/skills/` or other directories — all 5 plugin hosts read `skills/` directly.

## Core Commands & MCP Tools

- **CLI** (`uv run docx-lab`):
  - `uv run docx-lab inspect <template.docx> --out slots.json`
  - `uv run docx-lab fill <template.docx> <payload.json> -o <out.docx> --audit --pdf <out.pdf>`
  - `uv run docx-lab audit <out.docx> --strict`
  - `uv run --extra preview docx-lab pdf <out.docx> -o <out.pdf> --preview-dir ./previews --dpi 150`
- **FastMCP Stdio Server** (`uv run docx-lab-mcp`):
  - Exposes `inspect_docx_template`, `fill_docx_report`, `audit_docx_wps`, and `convert_docx_to_pdf`.
- Always patch `.docx` templates **in-place** to a new output path with `sanitize_wps=True` (never overwrite the user's original template).

## Multi-Platform Packaging Guardrails

- Keep root `plugin.json` strictly Antigravity-compliant (allowed top-level keys only; never add `$schema`, `license`, or `keywords`) and keep `mcp_config.json` using `${PLUGIN_ROOT}`.
- Keep each platform's MCP manifest isolated so variable syntaxes never collide:
  - Antigravity: `mcp_config.json` (`${PLUGIN_ROOT}`)
  - DeepSeek Harness (`dsh`): `package.json` + `cordis.patch.yml`
  - Claude Code: `.claude-plugin/{plugin,marketplace}.json` + `.mcp.json` (`${CLAUDE_PLUGIN_ROOT}`)
  - OpenAI Codex: `.codex-plugin/{plugin,mcp}.json` (`cwd: "."`) + `.agents/plugins/marketplace.json`
  - Cursor: `.cursor-plugin/{plugin,marketplace,mcp}.json` (`${CURSOR_PLUGIN_ROOT}`; note Cursor's strict `additionalProperties: false` — never add `url` to `author` or `owner`)
- Keep `"version"` synchronized across `pyproject.toml`, `plugin.json`, `package.json`, `.claude-plugin/plugin.json`, `.claude-plugin/marketplace.json`, `.codex-plugin/plugin.json`, and `.cursor-plugin/plugin.json`.

## Verification Gates

Run all checks before committing changes:

```bash
uv run --extra dev pytest -v
uv run --extra dev python eval/run_eval.py --check
agy plugin validate .
```

*(Note: `agy plugin validate .` passes with exit code `0`; its two `never loaded` warnings for `.mcp.json` and root `AGENTS.md` are expected in a multi-platform repo because those files target Claude Code and Codex/Cursor respectively.)*
