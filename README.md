<h1 align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/astra-wordmark-dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="docs/assets/astra-wordmark-light.svg" />
    <img src="docs/assets/astra-wordmark-light.svg" width="320" alt="ASTra by Attentionform" />
  </picture>
</h1>

<p align="center">
  <strong>Let AI edit Word files. See what changed, and undo it.</strong><br />
  By default, a change that would add a schema error to the file is not saved.
</p>

<p align="center">
  <a href="docs/start.md">Start</a> &nbsp;·&nbsp;
  <a href="docs/README.md">Docs</a> &nbsp;·&nbsp;
  <a href="docs/companies.md">For companies</a> &nbsp;·&nbsp;
  <a href="docs/upgrade-0.5.4-to-0.6.0.md">Upgrade guide</a> &nbsp;·&nbsp;
  <a href="https://discord.gg/N66TCBb6WM">Discord</a>
</p>

<p align="center">
  <img src="docs/assets/example-before-after.png" width="760" alt="Before and after editing section 4 of a report: a fourth numbered risk is added and checked against the schema before saving." />
</p>

## Why ASTra

A `.docx` file is zipped XML. An AI or script that reads raw XML wastes context, and one that edits XML directly can produce a file Word rejects or change things nobody asked for, with no easy way to review or undo.

ASTra is built for companies automating Word documents or building document editing into a product, and is free for individuals and qualifying organizations.

1. **Changes you can trust:** every batch applies all or none, edits can be written as Word tracked changes, history lets you revert saved states, and each save is checked against the Office Open XML schema.
2. **One behavior everywhere:** assistant (MCP), terminal, Python, and TypeScript run the same engine, and HTTP server mode serves the same tools.
3. **Runs where you run it:** on your machine or your own server, with no Word required, no telemetry, and no document sent to Attentionform. The one request ASTra makes on its own is a daily check for a newer version; it carries nothing about you or a document, and `astra update --notice off` or `ASTRA_UPDATE_CHECK=off` turns it off.

## Complete example

Install the terminal tool (requires Node.js 22.19 or newer), create a letter, turn on history, make a tracked change, inspect history, and undo it:

```bash
npm install -g @attentionform/astra
astra create letter.docx --template letter
astra history letter.docx --init
astra replace letter.docx "Dear" "Hello" --track-changes
astra history letter.docx
astra revert letter.docx --steps 1
```

In `letter.docx`, `Dear` becomes a tracked deletion and `Hello` a tracked insertion that you review in Word, saved only after the schema check passes. `astra revert --steps 1` restores the state before the edit.

## Install

| Way in | Command | Notes |
| --- | --- | --- |
| AI assistant (MCP) | `curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh \| sh` (macOS/Linux)<br>`irm https://github.com/Attentionform/astra/releases/latest/download/install.ps1 \| iex` (Windows) | Installs `astra`, its validator, and runs `astra setup` to add the skill and MCP server. |
| Terminal | Same install script, or `npm install -g @attentionform/astra` | npm needs Node.js 22.19 or newer. |
| Python (SDK only) | `pip install attentionform-astra` | Python 3.10+. Installs the SDK and validator wheel; adds no `astra` command. |
| TypeScript | `npm install @attentionform/astra-engine` | Node.js 22.19 or newer. Use `Document` for checked saves and history. |

**If something does not work:** restart your assistant and run `astra doctor`. A path outside the allowed folders gives `E_SANDBOX`.

**Deployment note:** to serve the same tools over HTTP for a web or mobile app, run `astra serve --http` or use the container image; see [Server mode](docs/server-mode.md). Alpine and other musl Linux systems are not supported. Standalone downloads are unsigned; see [Start](docs/start.md) to verify checksums and handle OS warnings.

## What it can do

| Area | Capabilities |
| --- | --- |
| Read & search | Compact outline with stable node IDs (`outline`, `compact`, `standard`, `full`), paging, token caps, stats, and text/regex search across body, tables, headers, footers, notes, and comments. |
| Edit & batch | 28 operations applied as one atomic batch (all or none), including `replace`, `insert`, `delete`, `style`, `table`, `chart`, `image`, `equation`, `field`, `list`, `callout`, and `fill`. |
| Tracked review | Tracked changes and comments reviewed in Word, accept/reject operations, and margin-markup PDF/image previews. |
| Templates & layout | 11 built-in templates, Word files as templates, one filled copy per row of a CSV file, Markdown import/compose with style guides, sections, headers/footers, columns, paper sizes, page borders, watermarks, and cross-references. |
| Check & undo | Office Open XML schema check before saving, `normalize` repair, conflict check (`E_CONFLICT`) when a file changed on disk, history with `revert`/`redo`, and exact original recovery. |
| Clean & export | Remove author names, ids, document properties and picture data; accept or keep tracked changes, and remove or keep comments and hidden text as you choose; redact detected personal data in the text on request; export to PDF, HTML, or Markdown. |
| Agent integration | 22 tools over MCP stdio, HTTP server, stdio worker, TypeScript `createAgentToolkit`, and Python `AgentTools`. |

## What it is not, and limits

- **No screen editor:** there is no window, toolbar, or cursor.
- **Pictures and PDFs need a renderer:** Microsoft Word (Windows) or LibreOffice, plus Poppler when needed for page images.
- **A schema check is not a layout check:** it verifies Office Open XML rules, not how Word draws the page.
- **History (undo) defaults:** automatic for file saves in the assistant (MCP) and Python. Opt-in in the terminal (`astra history <file> --init`) and TypeScript `Document` (`history: true`). In-memory documents and the low-level parser keep no history. The `.astra` folder keeps earlier content, including text that sanitizing later removes.
- **Save check and conflicts:** by default a save refuses errors not already in the file by comparing counts of errors with the same signature (part, error kind, unindexed path); fixing one error and adding another of the same signature can cancel out. Use strict mode (`--strict`, `strict: true`, `strictValidation: true`) to refuse all errors. Before writing a session's own file, ASTra checks for outside changes (`E_CONFLICT`) without a file lock, so a change in the instant between check and write is not covered.

## License

ASTra is source-available under the [Business Source License 1.1](LICENSE) (`BUSL-1.1`, not open source); it is free for evaluation, development, testing and demonstration, for individuals working alone (their own work and one-job-at-a-time client deliverables, not a product offered to others or an employer's internal operations), for accredited schools and universities, qualifying non-profits and public bodies, for internal use by for-profit organizations with both under USD 250,000 gross revenue and no more than 10 people (counting affiliates), and inside a product or service with substantial functionality of its own whose gross revenue is under USD 250,000. Any other production use — and any competing offering, such as hosting ASTra or exposing a thin API or MCP wrapper — requires a commercial license (see [pricing](https://attentionform.com/pricing) or write to `astra@attentionform.com`), and each version converts to Apache License, Version 2.0 four years after release.

## Links

- **Docs:** [Menu](docs/README.md) · [Start](docs/start.md) · [Guides](docs/guides.md) · [Saving & history](docs/saving-and-history.md) · [CLI](docs/cli-guide.md) · [MCP](docs/mcp-specification.md) · [Python](docs/python-sdk.md) · [Server](docs/server-mode.md)
- **Company & policies:** [For companies](docs/companies.md) · [Licensing](LICENSING.md) · [Security](SECURITY.md) · [Contributing](CONTRIBUTING.md) · [Changelog](CHANGELOG.md)
- **Community:** [Website](https://attentionform.com) · [Discord](https://discord.gg/N66TCBb6WM) · [Issues](https://github.com/Attentionform/astra/issues)
