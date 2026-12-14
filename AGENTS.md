# AGENTS.md — docx-lab-plugin

Guidance for AI coding agents working in or invoking `docx-lab-plugin`.

## Skill Source of Truth

- Follow [`skills/docx-lab/SKILL.md`](./skills/docx-lab/SKILL.md) whenever reading, editing or creating `.docx` files.
- Do **not** duplicate or symlink the skill into other directories — all plugin hosts read `skills/` directly.

## Core Commands & MCP Tools

- **CLI** (`uv run docx-lab`): `inspect <file.docx>`, `edit <file.docx> <ops.json> -o <out.docx>`, `create <spec.json> -o <out.docx>`.
- **MCP stdio server** (`uv run docx-lab-mcp`): `inspect_docx_structure`, `edit_docx_file`, `create_docx_file`.
- Write to a new output path; never overwrite the user's original unless asked (`overwrite=true`).

## Code Layout

| Module | Role |
| :--- | :--- |
| `ooxml.py` | Schema orders, text hygiene, geometry, open/atomic save, package fixes (drawing-ID dedupe, `ulTrailSpace`) |
| `blocks.py` | Shared block renderer (headings, paragraphs, lists, tables, images, code, page breaks) |
| `editor.py` | Edit operations and locators |
| `form.py` | Template filling (cover blanks + table sections) |
| `builder.py` | New documents from a JSON spec |
| `inspector.py` | Structure summary |

Rules: insert XML children with `insert_in_schema_order`; never rewrite parts of the document the operation did not touch; check lxml elements with `is not None` (FutureWarning is a test error).

## Multi-Platform Packaging Guardrails

- Keep root `plugin.json` strictly Antigravity-compliant and `mcp_config.json` using `${PLUGIN_ROOT}`.
- Platform manifests: Antigravity `mcp_config.json`; DSH `package.json` + `cordis.patch.yml`; Claude Code `.claude-plugin/` + `.mcp.json`; Codex `.codex-plugin/` + `.agents/plugins/marketplace.json`; Cursor `.cursor-plugin/` (no `url` in `author`/`owner`).
- Keep `"version"` synchronized across `pyproject.toml`, `plugin.json`, `package.json`, `.claude-plugin/*.json`, `.codex-plugin/plugin.json`, `.cursor-plugin/plugin.json` and `src/docx_lab_plugin/__init__.py`.

## Before Committing

```bash
uv run --extra dev pytest -q
```
