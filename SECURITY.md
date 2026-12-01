# Security Policy

## Security Model & Local-First Design

`docx-lab-plugin` processes `.docx`, JSON, image, and `.pdf` files **entirely locally** on your machine:

- **No telemetry or outbound network requests**: Neither the CLI, Python SDK, nor the MCP stdio server sends document content to external servers.
- **Hardened XML parsing**: The OOXML auditor (`src/docx_lab_plugin/auditor.py`) parses all `.xml` and `.rels` archive members using `lxml.etree.XMLParser(resolve_entities=False, no_network=True)` to guard against XXE (XML External Entity) attacks.
- **Safe subprocess invocation**: Optional LibreOffice fallback invokes `soffice` with explicit argument arrays (`shell=False`) and an isolated temporary user profile directory.
- **Non-destructive template handling**: The CLI and MCP tools write to a separate `output_path` and never mutate the source template in-place on disk unless the caller explicitly passes the same path.

> [!IMPORTANT]
> When exposing `docx-lab-mcp` to an AI agent, remember that the server operates with the local filesystem permissions of the process that launches it. Treat untrusted `.docx` templates and JSON payloads carefully, and keep the MCP server bound to local `stdio` transport rather than exposing it over an untrusted network.

## Supported Versions

| Version | Supported |
| :--- | :---: |
| `0.1.x` | Yes |

## Reporting a Vulnerability

If you discover a security vulnerability (for example, XML parsing issues, path traversal, or archive handling bugs), please **do not** open a public GitHub issue with exploit details.

Instead, report it privately via **GitHub Security Advisories** on the repository:
- https://github.com/eljcf/docx-lab-plugin/security/advisories/new

Please include:
- Affected version and operating system
- Minimal reproduction steps or anonymized sample input
- Impact assessment and any suggested mitigation

We aim to acknowledge reports within 72 hours and provide a fix or mitigation guidance promptly.
