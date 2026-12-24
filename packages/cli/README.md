# @attentionform/astra

> **ASTra** — Let AI edit Word files. See what changed, and undo it.
> By default, a change that would add a schema error to the file is not saved.
>
> - **Not a screen editor.** Page images and PDFs need Word (Windows) or LibreOffice. A schema check is not a layout check.
> - **History (undo):** automatic for file saves in the assistant (MCP) and Python; opt-in in the terminal (`astra history <file> --init`) and TypeScript `Document` (`history: true`).
> - **License:** Business Source License 1.1 (`BUSL-1.1`, source-available, not open source). Free for individuals working alone, schools, qualifying non-profits, public bodies, small organizations (under USD 250,000 gross revenue and at most 10 people), and products under USD 250,000 gross revenue; competing offerings require a commercial license. Each version converts to Apache-2.0 four years after release.
> - **Links:** [Docs](https://github.com/Attentionform/astra/blob/main/docs/README.md) · [For companies](https://github.com/Attentionform/astra/blob/main/docs/companies.md) · [Discord](https://discord.gg/N66TCBb6WM)

The official command-line interface for the ASTra document engine (`astra`).

`@attentionform/astra` provides high-performance terminal inspection, ECMA-376 schema validation, atomic batch editing, privacy sanitization, and multi-format export for Microsoft Word (`.docx`) files.

---

## Quickstart

### Run with `npx` (Zero Install)

Run commands immediately without installing locally:

```bash
npx -y @attentionform/astra --help
```

### Install Globally

```bash
npm install -g @attentionform/astra
astra --help
```

### 3-Minute Tour

```bash
# 1. Create a document from an executive template
astra create proposal.docx --template report

# 2. Inspect document structure in token-compact notation
astra inspect proposal.docx --fidelity compact

# 3. Search for headings or paragraphs to find stable node IDs
astra search proposal.docx "Executive"

# 4. Append a new paragraph atomically
astra batch proposal.docx --append "Project timeline spans 6 months."

# 5. Export to PDF and Markdown
astra export proposal.docx --format pdf -o proposal.pdf
astra export proposal.docx --format markdown -o proposal.md

# 6. Sanitize metadata before external sharing
astra sanitize proposal.docx proposal_clean.docx
```

---

## Command Overview

| Command | Description | Example |
|---|---|---|
| `inspect` | Displays TOON outline, table grids, and node IDs | `astra inspect doc.docx --fidelity compact` |
| `validate` | Checks ECMA-376 schema conformance and package integrity | `astra validate doc.docx` |
| `batch` | Applies atomic operations or JSON streams with rollback | `astra batch doc.docx ops.json` |
| `replace` | Replaces text and keeps its formatting | `astra replace doc.docx "New York" "Delaware"` |
| `append` | Adds a paragraph at the end, or at the end of a section | `astra append doc.docx "A second risk." --after "Risks"` |
| `fill` | Lists and fills the placeholders of a template | `astra fill doc.docx --set client="Acme"` |
| `search` | Searches text across nodes with literal or regex matching | `astra search doc.docx "Revenue" --limit 5` |
| `create` | Generates a fresh `.docx` from one of the 11 built-in templates | `astra create new.docx --template memo` |
| `import` | Compiles Markdown files directly into `.docx` | `astra import spec.md -o spec.docx` |
| `compose` | Adds Markdown to an existing `.docx`, at an anchor | `astra compose doc.docx part.md --anchor <id>` |
| `skill` | Installs the ASTra skill for a coding agent | `astra skill install --agent claude` |
| `setup` | Asks which AI assistants to connect, then installs the skill and the MCP server in them | `astra setup` |
| `mcp` | Runs the MCP server, and `add`, `remove` or `list` it in an assistant's settings | `astra mcp add claude` |
| `guide` | Lists style guides, shows what one sets, and writes a starter guide | `astra guide show corporate` |
| `template` | Lists the built-in templates and renders the first page of one | `astra template preview report --out report.png` |
| `config` | Shows the defaults that `astra.json` gives here | `astra config show` |
| `doctor` | Says what works on this machine and how to get what is missing | `astra doctor` |
| `update` | Updates every ASTra program in use, after listing them and asking | `astra update` |
| `session` | Edits one document in many steps without a new process each time | `astra session open report.docx` |
| `export` | Headless export to PDF, HTML, or Markdown | `astra export doc.docx --format pdf` |
| `sanitize` | Removes metadata; tracked changes, comments, macros and hidden text as you say; personal data in the text with `--redact-pii` | `astra sanitize doc.docx clean.docx --profile recipient` |
| `normalize` | Canonicalizes XML namespaces and fixes element ordering | `astra normalize doc.docx` |
| `stats` | Reports word count, paragraph count, and estimated pages | `astra stats doc.docx` |
| `visual` | Renders one saved-file page to PNG/JPEG via a headless renderer (Word on Windows when installed, else LibreOffice) | `astra visual doc.docx --out render.png` |
| `history` | Lists recorded sidecar commits, newest first (read-only) | `astra history doc.docx` |
| `revert` | Restores the package state recorded N commits back, as a new commit | `astra revert doc.docx --steps 1` |
| `redo` | Re-applies the state replaced by the most recent revert | `astra redo doc.docx` |

---

## Command Reference

Each command lists its job in one line; run `astra <command> --help` for the full flag table and `--json` for scripting.

### 1. Inspect Document (`astra inspect`)
Structure, node IDs, and document stats; `--visual` adds spatial telemetry plus one headless page render.

### 2. Validate Document (`astra validate`)
ECMA-376 schema conformance and package integrity; never writes.

### 3. Sanitize Document (`astra sanitize`)
Removes author names, edit-session ids, document properties and picture metadata, and keeps the text. A document with tracked changes, comments, macros or hidden text also needs `--profile recipient` (accept tracked changes; remove comments, macros and hidden text) or `--revisions accept|keep`, `--comments remove|keep`, `--macros strip|keep`, `--hidden-text remove|keep`. `--redact-pii` also redacts emails, phone numbers and card and social security numbers. It lists what stays for you to check, such as picture descriptions and embedded files.

### 4. Atomic Batch Operations (`astra batch`)
Applies an ops file with rollback; supports `--stream`, `--matrix`, and shortcut flags. `--matrix` writes one copy per CSV row and fills `{{column}}` in the document, the operations and `--out`.

### 5. Replace Text (`astra replace`)
Changes text in the body, tables, headers and footers; several matches are listed and refused without `--all`.

### 6. Append a Paragraph (`astra append`)
Adds a paragraph at the end, or with `--after "heading"` at the end of that section.

### 7. Fill Placeholders (`astra fill`)
Lists what a template left to fill in; `--set name=value` fills it.

### 8. Repair Legacy Files (`astra normalize`)
Canonicalizes XML namespaces and fixes element ordering.

### 9. Multi-Format Export (`astra export`)
Exports to PDF, HTML, or Markdown.

### 10. Full-Text Search (`astra search`)
Finds node IDs by literal or regex text match.

### 11. Create Document (`astra create`)
Generates a fresh `.docx` from a bundled template.

### 12. Import Markdown (`astra import`)
Compiles a Markdown file into a `.docx`.

### 13. Add Markdown to a Document (`astra compose`)
Adds Markdown to a `.docx` that exists, at a node id, `start` or `end`, before or after it. Same compose function as the MCP tool `compose_document`.

### 14. Agent Skill (`astra skill`)
Installs the ASTra skill, a short guide that teaches a coding agent the read, edit, review, layout, check and undo workflow, for Claude Code, Codex, Gemini CLI, opencode, Antigravity, Cursor or VS Code. The skill is part of the program and carries its version.

### 15. Set Up AI Assistants (`astra setup`)
Connects ASTra to the AI assistants on this computer: installs the skill and the MCP server in each one you pick, and limits them to the folder you name. See the CLI Guide.

### 16. MCP Server (`astra mcp`)
Serves the tools to an agent. `astra mcp add`, `remove` and `list` change the settings of an assistant.

### 17. Style Guides (`astra guide`)
`guide list` names the guides that come with ASTra, `guide show <name|path>` gives every key that a guide sets with what the key changes, and `guide init <file.md>` writes a guide to start from. A name or a path goes to `--style-guide`.

### 18. Templates (`astra template`)
`template list` names the built-in templates, what each is for and what there is to fill. `template preview <name> --out page.png` renders the first page, with `--style-guide` to see the look of a guide. `template recipe <name>` prints the operations that draw it, as `batch` takes them.

### 19. Project Defaults (`astra config`)
An `astra.json` in a project folder sets the default style guide, template, author and page of the command line. `config show` prints what applies here. A flag always wins.

### 20. Machine Check (`astra doctor`)
Checks the validator, the programs that draw page images and PDF, the history folder and `astra.json`, and says how to get what is missing.

### 21. Edit Session (`astra session`)
Edits one document in many steps without starting a new process for each: `session open`, then `session batch`, `session call`, `session save` and `session close`. A background process holds the open documents, as an MCP session does. The file does not change until `save`. If the background process stops or crashes, the unsaved edits are lost and the next command says so.

### 22. Document Statistics (`astra stats`)
Word, paragraph, and page counts (deterministic estimate).

### 23. Visual Page Rendering (`astra visual`)
Renders one saved-file page to PNG/JPEG via a headless renderer (same renderer as `inspect --visual`).

- `--renderer auto|word|libreoffice` picks the DOCX-to-PDF program. `auto` is Word on Windows when it is installed, else LibreOffice, and LibreOffice again if Word fails; on Linux and macOS it is LibreOffice. `word` is Windows only and never falls back. Env `ASTRA_RENDERER`.
- `--pdf-to-image auto|windows|poppler` picks the page-image program. On Windows `auto` tries the built-in renderer, then Poppler. Env `ASTRA_PDF_TO_IMAGE`.
- `--allow-network-references` lets the renderer load content from network locations the document names. Default: not loaded (the references are changed on a copy). Env `ASTRA_ALLOW_NETWORK_REFERENCES=1`.

- `--show-markup` draws tracked changes and comments in the render (default: Word draws content only, LibreOffice draws tracked changes but no comments). The output shows author names, deleted text and comments. Env `ASTRA_SHOW_MARKUP=1`; `--no-show-markup` overrides it.

`export --format pdf` takes `--renderer`, the network flag and `--show-markup` too.

### 24. Document History (`astra history`)
Lists recorded sidecar commits newest first; read-only; `--init` (alias `--track`) records the current file as the baseline when no sidecar exists yet.

### 25. Revert to Recorded State (`astra revert`)
Restores the package state `--steps <n>` commits back (every package part, comment metadata and document properties included) and records the restore as a new commit (append-only). Older histories that hold fewer parts print a warning when restored; `preview-revert` previews the same change read-only.

### 26. Redo Reverted State (`astra redo`)
Re-applies the state replaced by the most recent revert (one redo per revert head).

### 27. Update (`astra update`)
Lists every ASTra program that the terminal or an assistant starts, asks, and updates each the way it was installed: the installed program by the installer of the release, a global npm package by its npm. The skill is refreshed and each assistant keeps its folders. `--check` changes nothing, `--yes` does not ask, `--this-only` updates only the copy that runs, and `--notice off` (or `ASTRA_UPDATE_CHECK=off`) stops the daily line about new versions.

---

## Global Flags

These flags work across all subcommands:

| Flag | Purpose |
|---|---|
| `--json` | Emits single-line structured JSON on `stdout` for CI/CD scripting and `jq` pipelines. |
| `--verbose` | Emits detailed operational diagnostics on `stderr`. |
| `--version` | Displays current CLI version and exits with `0`. |
| `--help`, `-h` | Displays help information for any command (`astra <command> --help`). |

---

## Practical CLI Recipes

### 5. Editing Without an Ops File
Quickly replace targeted text without needing to write JSON operations:

```bash
# Replaces the words, not the whole paragraph
astra replace doc.docx "Draft Status" "Final Approved"
# Replaces the whole paragraph that contains the text
astra batch doc.docx --target-text "Draft Status" --append "Final Approved"
```

### 6. High-Throughput Batch Automation
Pipe JSON operations directly via `stdin`:

```bash
cat operations.json | astra batch doc.docx - --out modified.docx
```

### 7. CI/CD Schema Verification
Integrate ASTra into automated build pipelines:

```bash
# Returns exit code 0 if valid, 1 if schema violations are found
astra validate generated_report.docx --json | jq .ok
```

### 8. Privacy Sanitization for Public Distribution
Remove author names, editing history, and metadata:

```bash
# Removes metadata and edit-session ids; the text stays. A document with tracked changes,
# comments, macros or hidden text is refused until you say what to do with them.
astra sanitize draft.docx public.docx

# For a copy to send outside: also accepts tracked changes and removes comments, macros and hidden text
astra sanitize draft.docx client_final.docx --profile recipient

# The same, and replaces email addresses, phone numbers and card numbers in the text
astra sanitize draft.docx client_final.docx --profile recipient --redact-pii
```

### 9. Multi-Page Visual Telemetry
Inspect layout and generate high-resolution PNG previews:

```bash
astra inspect doc.docx --visual --format png
```

---

## Dates, authors and reproducible output

By default ASTra writes the **current time** into tracked changes, comments and document properties, and attributes them to the author you give: an `author` on the operation, else `--author <name>` (or `ASTRA_AUTHOR`) for the run, else `ASTra`. Any revision or comment operation also takes an explicit ISO 8601 `date`.

For **byte-identical output** (same input twice gives the same bytes), pass `--reproducible`, or set `ASTRA_REPRODUCIBLE=1` or `SOURCE_DATE_EPOCH`. Timestamps, ids and document properties are then pinned to `SOURCE_DATE_EPOCH`, else `1980-01-01Z`. `--no-reproducible` (or `ASTRA_NO_REPRODUCIBLE=1`) forces real values even when one of those is set.

---

## Exit Code Contract

ASTra enforces a strict, predictable exit code contract for headless automation:

| Exit Code | Meaning | Common Causes |
|:---:|---|---|
| `0` | **Success** | Operation completed successfully, document validated. |
| `1` | **Operational Failure** | File not found, corrupted XML archive, schema validation failed, or batch rolled back. |
| `2` | **Usage Error** | Unknown flag, missing required positional arguments, or file overwrite conflict without `--force`. |

---

## Local Development

```bash
# Build CLI bundle
npm run build:packages

# Run local CLI binary
node packages/cli/dist/cli.js --help
```

---

## License

Business Source License 1.1 (`BUSL-1.1`): source-available. Who can use it for free and who needs a commercial license is set out at https://attentionform.com/licensing. Plans and prices: https://attentionform.com/pricing. Each version converts to Apache-2.0 four years after release. See [LICENSE](LICENSE) and write to astra@attentionform.com for a commercial license.

### Recover the original file

Run `astra history report.docx --init` before editing to opt into history and exact original capture. `astra history report.docx --export-original original.docx` writes the verified original to a new file; add `--force` to replace an existing destination. `astra history report.docx --restore-original` restores it in place, refusing unrecorded disk changes and appending history. History output reports whether an original is available. If restore succeeds with `durabilityUnconfirmed: true` in JSON, the exact bytes were replaced but the filesystem did not confirm that the directory update was durably synced. Older histories are not migrated. Sanitize cleans only the working document; the retained original and history can still contain sensitive data. Only direct original recovery promises exact bytes; normal saves and revert/redo can reserialize the DOCX.

The guarantee needs a history created with original capture, the history folder intact, and one ASTra process at a time on the document: concurrent writers on one file are not locked (saving over a file changed outside a session fails with `E_CONFLICT`, without a file lock). A crash can leave a temporary `.original.snapshot.astra-tmp-<uuid>` file or an `.astra-init.lock`; never delete `original.snapshot` itself. See [the CLI guide](../../docs/cli-guide.md#what-the-original-recovery-guarantee-covers) for the exact conditions and the step-by-step clearing procedure.
