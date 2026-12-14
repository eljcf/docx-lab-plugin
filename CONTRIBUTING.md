# Contributing to `docx-lab-plugin`

Thank you for your interest in contributing! We welcome bug reports, real-world `.docx` edge-case templates (anonymized), WPS compatibility fixes, documentation improvements, and tests.

## Project Scope

To keep the tool focused and reliable:

- **In scope**: Reading, in-place editing and creation of `.docx` files that open cleanly in Microsoft Word and WPS Office, plus the CLI/SDK/MCP interfaces.
- **Out of scope**: PDF conversion/preview, document validation pipelines, template libraries, WYSIWYG UIs and cloud APIs.

## Development Setup

The project uses [`uv`](https://docs.astral.sh/uv/) and requires **Python 3.10+**.

```bash
git clone https://github.com/eljcf/docx-lab-plugin.git
cd docx-lab-plugin

# Install core and test dependencies
uv sync --extra dev
```

## Running Tests

Before opening a pull request, please ensure all checks pass locally with zero warnings:

```bash
uv run --extra dev pytest -q
```

## Coding & OOXML Guidelines

- **Cross-platform by default**: Use `pathlib.Path` and explicit `encoding="utf-8"` on all file I/O. Code must pass CI on Ubuntu, macOS, and Windows.
- **Strict lxml hygiene**: Always check `element is not None` instead of relying on truthiness (`if element:`), as `pyproject.toml` treats `FutureWarning` as a test error.
- **Preserve untouched XML**: Never create phantom header/footer XML parts or rewrite styles outside the target slots. Follow OOXML `CT_TblPr` / `CT_TcPr` / `CT_TrPr` / `CT_PPr` / `CT_RPr` child element ordering.
- **No unverified claims**: Any new feature or compatibility fix should include a targeted test case in `tests/`.

## Pull Request Checklist

1. Fork the repository and create a descriptive branch (`fix/...` or `feat/...`).
2. Add or update unit/integration tests covering your changes.
3. Run `uv run --extra dev pytest -q`.
4. Update `README.md` / `README_EN.md` (if CLI, SDK, or MCP interfaces changed).
5. Open a PR with a clear description of the problem, reproduction case, and verification output.
