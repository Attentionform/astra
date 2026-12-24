# Documentation

Everything you need to install, use, understand, and run ASTra.

## Menu

| Section | Page | What it covers |
| --- | --- | --- |
| **Start** | [Start](start.md) | Install (all ways, unsigned-program warnings, checksum check, LibreOffice/Poppler), history defaults, and one first task per way in. |
| **Guides** | [Task guides](guides.md) | Review a contract; write a report; templates, brand and fill; many copies from a CSV; tables and charts; equations and cross-references; clean before sharing. |
| | [Page layout](page-layout.md) | Paper size, margins, orientation, sections, headers and footers, columns, page borders, and multi-level lists. |
| | [Reading documents](reading-documents.md) | Choosing outline, compact, standard, or full views, paging, and token caps. |
| | [Manual citations](citations-manual-pattern.md) | Keeping manual reference lists alongside footnotes and endnotes. |
| | [Agent skills](skills.md) | Installing the bundled ASTra skill for Claude Code, Codex, Gemini CLI, opencode, Antigravity, Cursor, and VS Code. |
| **Concepts** | [Architecture](architecture.md) | How ASTra parses, indexes, validates, and exports `.docx` files. |
| | [Saving, checking, and history](saving-and-history.md) | Schema check before save, conflict check (`E_CONFLICT`), history defaults, revert/redo, exact original recovery, and retention notes. |
| | [Security](security.md) | Trust boundaries, allowed folders, in-memory zip handling, XXE/SVG/network-reference defenses, sanitization, and markup renders. |
| **Reference** | [MCP specification](mcp-specification.md) | All 22 MCP tools, parameters, TOON flags, units, and error taxonomy. |
| | [CLI guide](cli-guide.md) | Every `astra` command, flags, exit codes, recipes, and style guides. |
| | [Operations reference](../packages/mcp-server/README.md) | Full tool parameter tables (`astra help batch <action>` prints any operation's keys and examples). |
| | [TypeScript SDK and agent toolkit](typescript-sdk.md) | `@attentionform/astra-engine` public entry points, `Document`, `createAgentToolkit`, and examples. |
| | [Python SDK and agent tools](python-sdk.md) | `Astra`, `AsyncAstra`, `Document`, `AgentTools`, split wheels, and in-memory mode. |
| | [OEM and multi-tenant embedding](oem-embedding.md) | Embedding ASTra in a product across TypeScript, Python, and HTTP/Docker, isolation, quotas, and licensing. |
| | [Server mode](server-mode.md) | `astra serve --http`, HTTP endpoints, limits, safety controls, and Docker deployment. |
| | [Worker protocol](worker-protocol.md) | JSON-lines worker (`astra --stdio-worker`) protocol. |
| | [Errors and settings](reference-errors-and-settings.md) | Error codes, Python exceptions, `astra.json` project defaults, and environment variables. |
| **For companies** | [For companies](companies.md) | Security summary, licensing summary, support plans, supply chain notes, and contact. |
| **Upgrade** | [Upgrade guide](upgrade-0.5.4-to-0.6.0.md) | Moving to 0.6.0: breaking changes, conflict checks, Python split wheels, setup commands, and checklist. |
| **Validator** | [OOXML validator](../packages/ooxml-validator/README.md) | `@attentionform/ooxml-validator` CLI, API, document families, and supported platforms. |
| **Help** | [Contributing](contributing.md) | Source checkout, build, tests, and pull request rules. |
| | [Releasing](releasing.md) | Release workflow, versions, standalone archives, PyPI split wheels, and recovery steps. |
| | [Security policy](../SECURITY.md) | Reporting a vulnerability, targets, and scope. |
| | [Licensing](../LICENSING.md) | Plain-language guide to the Business Source License 1.1 (`LICENSE`). |
| | [Discord](https://discord.gg/N66TCBb6WM) | Ask questions or report issues. |
