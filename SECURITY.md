# Security Policy

## Security Model & Local-First Design

`docx-lab-plugin` processes `.docx`, JSON and image files **entirely locally** on your machine:

- **No telemetry or outbound network requests**: Neither the CLI, Python SDK, nor the MCP stdio server sends document content to external servers.
- **Hardened XML parsing**: Documents are parsed by `python-docx`, whose lxml parser disables entity resolution, guarding against XXE (XML External Entity) attacks.
- **No subprocesses**: The package never launches external programs.
- **Non-destructive editing**: Output goes to a separate path; writing over the input requires an explicit `overwrite=true`. Saves are atomic (temp file + rename).

> [!IMPORTANT]
> When exposing `docx-lab-mcp` to an AI agent, remember that the server operates with the local filesystem permissions of the process that launches it. Treat untrusted `.docx` templates and JSON payloads carefully, and keep the MCP server bound to local `stdio` transport rather than exposing it over an untrusted network.

## Supported Versions

| Version | Supported |
| :--- | :---: |
| `0.2.x` | Yes |
| `0.1.x` | No |

## Reporting a Vulnerability

If you discover a security vulnerability (for example, XML parsing issues, path traversal, or archive handling bugs), please **do not** open a public GitHub issue with exploit details.

Instead, report it privately via **GitHub Security Advisories** on the repository:
- https://github.com/eljcf/docx-lab-plugin/security/advisories/new

Please include:
- Affected version and operating system
- Minimal reproduction steps or anonymized sample input
- Impact assessment and any suggested mitigation

We aim to acknowledge reports within 72 hours and provide a fix or mitigation guidance promptly.
