# @attentionform/astra-mcp-server

> **ASTra** — Let AI edit Word files. See what changed, and undo it.
> By default, a change that would add a schema error to the file is not saved.
>
> - **Not a screen editor.** Page images and PDFs need Word (Windows) or LibreOffice. A schema check is not a layout check.
> - **History (undo):** automatic for file saves in the assistant (MCP) and Python; opt-in in the terminal (`astra history <file> --init`) and TypeScript `Document` (`history: true`).
> - **License:** Business Source License 1.1 (`BUSL-1.1`, source-available, not open source). Free for individuals working alone, schools, qualifying non-profits, public bodies, small organizations (under USD 250,000 gross revenue and at most 10 people), and products under USD 250,000 gross revenue; competing offerings require a commercial license. Each version converts to Apache-2.0 four years after release.
> - **Links:** [Docs](https://github.com/Attentionform/astra/blob/main/docs/README.md) · [For companies](https://github.com/Attentionform/astra/blob/main/docs/companies.md) · [Discord](https://discord.gg/N66TCBb6WM)

Official Model Context Protocol (MCP) server for the ASTra document engine.

`@attentionform/astra-mcp-server` exposes a comprehensive, 22-tool agentic interface over standard I/O (`stdio`). It enables AI coding assistants, including **Claude Desktop**, **Cursor**, **Windsurf**, **Cline**, and custom LLM agents, to inspect, query, mutate, and export Microsoft Word (`.docx`) documents with transactional integrity and zero schema corruption.

---

## Quickstart

### Run with `npx` (Recommended)

No installation required. Pass your document directory via `--allowed-dir`:

```bash
npx -y @attentionform/astra-mcp-server --allowed-dir /path/to/your/documents
```

> **Security Note:** ASTra enforces strict directory sandboxing. The server will only read and write files within directories explicitly declared via `--allowed-dir` (or the `ASTRA_EXTRA_DOC_ROOTS` environment variable). The path must be absolute and exist on disk. The named folders are the whole boundary: the system temp folder is not added. A symbolic link at or above a named folder is followed; a link below it that points outside it is refused.

**Validation.** `open_document` checks the file and reports `valid`, `invalid`, `timed-out` or `skipped`; it never refuses the open. A save is allowed when it adds no validator error beyond the ones the file had. Server flags: `--strict-validation` (also `ASTRA_STRICT_VALIDATION=1`) refuses every error; `--open-validation-timeout <ms>` (also `ASTRA_OPEN_VALIDATION_TIMEOUT_MS`) sets the wait at open, default 5000.

**Macros and size limits.** `open_document` takes `allowMacros` (keep macro parts) or `stripMacros` (remove the parts and every reference to them). The zip-bomb ceilings are `ASTRA_MAX_RATIO` (default 100) and `ASTRA_MAX_UNCOMPRESSED_BYTES`, read from the environment.

### Global Installation

```bash
npm install -g @attentionform/astra-mcp-server
astra-mcp-server --allowed-dir /path/to/your/documents
```

---

## As a library: the 22 tools for a model, in your process

The tools run in the engine, and this package serves them over MCP, HTTP and the stdio worker. A TypeScript program that wants the same 22 tools for its own AI agent, with no server, uses `createAgentToolkit` from `@attentionform/astra-engine/agent`:

```typescript
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

const kit = createAgentToolkit({ roots: ['/srv/contracts'], profile: 'full' }); // 'read' (4 tools), 'edit' (9) or 'full' (22)
const tools = kit.asAnthropicTools();      // or kit.asOpenAITools(), or kit.definitions
const outcome = await kit.call('open_document', { path: 'nda.docx' }); // { ok: true, result } or { ok: false, error: { code, message, remedy } }; it never throws
await kit.closeAll();
```

The tools, parameters, answers and errors are those of this server. See the engine README for the options.

## Client Integration

Add ASTra to your AI agent with a simple JSON snippet:

### 1. Claude Desktop
Add ASTra to your Claude Desktop configuration file:
- **macOS:** `~/Library/Application Support/Claude/claude_desktop_config.json`
- **Windows:** `%APPDATA%\Claude\claude_desktop_config.json`
- **Linux:** `~/.config/Claude/claude_desktop_config.json`

```json
{
  "mcpServers": {
    "astra": {
      "command": "npx",
      "args": [
        "-y",
        "@attentionform/astra-mcp-server",
        "--allowed-dir",
        "/absolute/path/to/your/documents"
      ],
      "env": {
        "NODE_ENV": "production"
      }
    }
  }
}
```

### 2. Cursor IDE
Create or edit `.cursor/mcp.json` in your project root:

```json
{
  "mcpServers": {
    "astra": {
      "command": "npx",
      "args": [
        "-y",
        "@attentionform/astra-mcp-server",
        "--allowed-dir",
        "${workspaceFolder}"
      ]
    }
  }
}
```

### 3. Windsurf
Add to your Windsurf MCP configuration (`~/.codeium/windsurf/mcp_config.json`):

```json
{
  "mcpServers": {
    "astra": {
      "command": "npx",
      "args": [
        "-y",
        "@attentionform/astra-mcp-server",
        "--allowed-dir",
        "/absolute/path/to/your/documents"
      ]
    }
  }
}
```

### 4. Cline (VS Code Extension)
In Cline's MCP settings tab, configure:
- **Server Name:** `astra`
- **Command:** `npx`
- **Args:** `["-y", "@attentionform/astra-mcp-server", "--allowed-dir", "${workspaceFolder}"]`

### Schema freshness (when tools change)

Every served tool ships a version-stamped JSON copy under `schemas/mcp/` (`x-generated-from` names the server build). Clients cache those shapes:

- **Memory caches** (Claude Desktop for the app lifespan, Cursor and Zed per session): restart the host app to pick up new tools.
- **Disk caches** (file-based setups that vendor the JSON copies): re-run the dump, then point the client at the fresh dir:

```bash
npx -y @attentionform/astra-mcp-server --dump-schemas ./fresh-schemas
npx -y @attentionform/astra-mcp-server --check-schemas ./fresh-schemas
```

`--check-schemas` exits `0` when every stamp matches the installed server and prints a stale-file warning with exit `1` otherwise. CI regenerates and diffs `schemas/mcp/` on every push, so a schema change without refreshed copies fails the build.

---

## The 22 MCP Tools

ASTra provides a complete set of 22 tools organized by capability. The server returns all 22 tools over `tools/list`:

### `open_document`
Opens a `.docx` file into an isolated in-memory editing session.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `path` | `string` | Yes | Absolute path to `.docx` file inside an allowed directory. |
| `sessionId` | `string` | No | Server-minted session id (deprecated to supply; test-only). |
| `summaryOnly` | `boolean` | No | Omitted or `true` returns a compact summary; `false` includes the full structural summary and styles XML. |
| `allowMacros` | `boolean` | No | Preserve macro parts byte-for-byte. |
| `stripMacros` | `boolean` | No | Strip macro parts upon loading. |
| `author` | `string` | No | Default author for tracked changes and comments in this session that do not name one (falls back to the server's `ASTRA_AUTHOR`, then `ASTra`). An operation's own `author` wins. |
| `validationTimeoutMs` | `integer` | No | How long to wait for the validator when the file is opened, in milliseconds. `0` skips the check. Default 5000, or the server flag `--open-validation-timeout` / `ASTRA_OPEN_VALIDATION_TIMEOUT_MS`. |

**Returns:** `{ ok: true, sessionId, revision, summary, evicted, validation }`. `validation` is `{ status: "valid" }`, `{ status: "invalid", preExistingErrors, messages, baselineComparable, note }` when the file already has validator errors, `{ status: "timed-out" }` or `{ status: "skipped" }`.

---

### `inspect_document`
Inspects document structure using Token-Optimized Outline Notation (TOON).

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `fidelity` | `string` | No | `"compact"` (default), `"standard"`, or `"full"`. |
| `sectionId` | `string` | No | Restrict outline to a specific section. |
| `maxTextLength` | `number` | No | Truncate run text at character limit. |
| `offset` | `number` | No | Pagination start row for document nodes only (default: 0). An offset past the last node is rejected. |
| `limit` | `number` | No | Maximum node rows to return (default: 50, max: 200). |
| `aroundNode` | `string` | No | Node ID to center the inspection window around. |
| `window` | `number` | No | Half-width of rows around `aroundNode` (default: 5). |
| `maxTokens` | `number` | No | Token budget cutoff on clean row boundary (200–8000). |
| `include` | `array` | No | Optional review records to include: `["comments"]`, `["revisions"]`, or both. |
| `reviewOffset` | `number` | No | Start record for the `include` lists (default: 0). Pages comments and revisions without moving the node window. |
| `reviewLimit` | `number` | No | Records per `include` list (default: 50; values above 50 are clamped to 50). |
| `commentId` | `number` | No | Specific comment ID to inspect. Needs `include:["comments"]`. |
| `revisionId` | `number` | No | Specific tracked revision ID to inspect. Needs `include:["revisions"]`. |

**Returns:** `{ ok: true, sessionId, revision, fidelity, palette, toonText, rowCount }`

---

### `search_content`
Search the whole document and return matching stable node IDs with text previews: body paragraphs, table cells, headers, footers, footnotes, endnotes, chart text and equations. Comments are searched with `scope`.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `query` | `string` | Yes | Search query string (1–500 characters). |
| `regex` | `boolean` | No | Treat query as a JavaScript regular expression, at most 200 characters (default: `false`). A pattern that takes longer than about 500 ms is stopped with `E_QUOTA`. |
| `scope` | `string` | No | `"body"` (default, everything except comments), `"comments"`, or `"all"`. |
| `caseSensitive` | `boolean` | No | Match case (default: `false`). |
| `section` | `string` | No | Keep only hits below a heading that holds this text. |
| `includeDeleted` | `boolean` | No | Also read text that a tracked change deleted; such hits say `revision: "deleted"`. |
| `offset` | `number` | No | Skip this many hits (default `0`). |
| `limit` | `number` | No | Hits to return, 1–200 (default `50`). |

**Returns:** `{ ok: true, sessionId, total, matches: [{ id?, nodeId?, cell?, paragraphId?, part, kind, headingPath, preview, match: { start, end }, revision? }], nextOffset?, hint? }`. One hit per paragraph or cell, at its first match. `total` counts every hit; `nextOffset` is the `offset` of the next page. `preview` is centred on the match and `match` gives its offsets inside the preview. `headingPath` lists the headings above the hit. A table hit has `cell`, a cell address such as `t_001:r3c1`, that you can pass as the `target` of `replace`, `style`, `namedStyle`, `clearFormat`, `hyperlink`, `bookmark` or `comment`. Cell addresses are `<tableId>:r<row>c<col>`, 1-based as `inspect_document` prints the grid (add `:p<n>` for a cell with several paragraphs). A note hit carries the id of the body node that holds its reference. A header or footer hit has no `id`: `part` names it and `paragraphId` is the stable id of the paragraph (the same on every read and after a save and reload). A comment hit has the id `comment:<n>`.

---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `query` | `string` | Yes | Search query string (1–500 characters). |
| `regex` | `boolean` | No | Treat query as regular expression (default: `false`). |
| `scope` | `string` | No | Search scope: `"body"` (default), `"comments"`, or `"all"`. |

**Returns:** `{ ok: true, sessionId, matches: [{ id, preview, cells? }], truncated? }`. At most 50 matches are returned; `truncated: true` says more exist. A table hit lists `cells`, up to five cell addresses such as `t_001:r3c1`, that you can pass as the `target` of `replace`, `style`, `namedStyle`, `clearFormat`, `hyperlink`, `bookmark` or `comment`. Cell addresses are `<tableId>:r<row>c<col>`, 1-based as `inspect_document` prints the grid (add `:p<n>` for a cell with several paragraphs).

---

### `execute_batch`
Executes an atomic array of typed operations with schema validation and rollback guarantees.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `operations` | `array` | Yes | Array of 1 to 500 typed operation objects. |
| `sequential` | `boolean` | No | Apply in the order given (default: `true`). With `false` the operations run in a fixed order by kind, and every failure is reported. Either way, a batch with a failure changes nothing. |
| `maxSteps` | `number` | No | Maximum execution steps before aborting. |
| `dryRun` | `boolean` | No | Check the batch and return `{dryRun:true,preview}` (the nodes it would change) without changing the document or its revision. |
| `allowedDir` | `string` | No | Jail directory for image `filePath` reads. |
| `styleGuide` | `string` | No | Per-batch style guide override (name or `.md` path). |

**Returns:** `{ ok: true, sessionId, appliedCount, revision, createdNodeIds, revisionsPending, revisionsUnresolved?, revisionsRemedy?, revisionResolution? }`. `revisionsPending` counts every revision element left (a move counts as each of its markers). After a `trackedChange` that left revisions it could not resolve, `revisionsUnresolved` counts them and `revisionsRemedy` lists kind, node and reason instead of repeating `acceptAll`. `revisionResolution` also lists `removedBookmarks`, `removedComments` and `staleLinks` when a removed paragraph carried them.

---

### `save_document`
Validates all modified XML parts against ECMA-376 schema and commits changes to disk.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `outPath` | `string` | No | Target path (defaults to original session path). |
| `message` | `string` | No | Commit log message for document history. |
| `author` | `string` | No | Author name for document history. |
| `allowMacros` | `boolean` | No | Explicit macro policy to keep macros on save. |
| `stripMacros` | `boolean` | No | Explicit macro policy to strip macros on save. |
| `strict` | `boolean` | No | Refuse every validator error, including errors the file already had when it was opened. Also refuses paragraphs that share a `w14:paraId`, which a save otherwise renumbers. Default: off, or the server flag `--strict-validation` / `ASTRA_STRICT_VALIDATION=1`. |
| `copy` | `boolean` | No | Write a copy to `outPath` (Word's Save a Copy): the session keeps its own file, unsaved changes and history; nothing is committed. Needs an `outPath` other than the document's own file. |
| `overwrite` | `boolean` | No | Write even when the file changed on disk after it was opened or last saved. Without it that save fails with `E_CONFLICT` and writes nothing. |

**Returns:** `{ ok: true, sessionId, path, revision, commitOid, validation }`. When the file already had validator errors and the edit added none, `validation` is `{ ok: false, tolerated: true, preExistingErrors, introducedErrors: 0, messages }`; otherwise `{ ok: true }`.

---

### `close_document`
Closes the active session and releases all in-memory resources.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Returns:** `{ ok: true, sessionId }`

---

### `new_document`
Creates a fresh `.docx` file from a template and opens it into a session. `blank` is one empty paragraph; the other nine templates are designed starting documents.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `outPath` | `string` | No | Destination file path inside an allowed directory. Leave it out to make the document in memory (no file is written until `save_document` with an `outPath`). |
| `template` | `string` | No | One of `blank` (default), `report`, `memo`, `letter`, `proposal`, `invoice`, `technical-spec`, `research-paper`, `research-paper-two-column`, `novel`, `newsletter`; or the path of a Word file (`.docx`, `.dotx`, `.docm`, `.dotm`) inside an allowed directory, which is only read: the new document keeps its styles, margins and headers, and Markdown composed onto it is appended after its content. |
| `variables` | `object` | No | Values for the variables of a Markdown template (`template` then ends in `.md`). A variable without a value is left as a placeholder `[name]`. |
| `stripMacros` | `boolean` | No | For a template file with macros (`.dotm`, `.docm`): remove them and make a plain document. Without it such a file is refused naming the parts. This tool writes `.docx` only; `astra create --allow-macros` keeps macros in a `.docm`. |
| `page` | `object` | No | `{ size, orientation, margins }`. `size` is a paper name (Letter default; Legal, Tabloid, Executive, Statement, Folio, A3, A4, A5, A6, B4, B5, B6), a size such as `"148x210mm"`, or `{ width, height }` (1 in to 22 in a side); `orientation` is `portrait` or `landscape`; `margins` is one length (`"20mm"`) or `{ top, bottom, left, right, header, footer, gutter }`. The template is built for that page. A page that cannot be laid out is refused with `E_VALIDATION`. The old `pageSize` was replaced by `page.size`. |
| `force` | `boolean` | No | Overwrite existing file if it exists (default: `false`). |
| `styleGuide` | `string` | No | Bundled guide name or guide `.md` path to attach. |
| `author` | `string` | No | Default author for tracked changes and comments in this session that do not name one (falls back to the server's `ASTRA_AUTHOR`, then `ASTra`). An operation's own `author` wins. |
| `sessionId` | `string` | No | Server-minted session id (deprecated to supply; test-only). |

**Returns:** `{ ok: true, path, sessionId, revision, template, bytes }`

---

### `compose_document`
Compiles a Markdown string into OOXML structures and applies them cleanly to the document.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `markdown` | `string` | Yes | Markdown source text to compile and apply. |
| `allowedDir` | `string` | No | Jail directory for resolving relative images and charts. |
| `styleGuide` | `string` | No | Bundled guide name or guide `.md` path to skin composition. |
| `dollarMath` | `boolean` | No | Treat `$...$` syntax as inline math (default: `false`). |
| `body` | `string` | No | `"replace"` removes the sample body of a built-in template even when a person edited it. Without it an edited sample body is kept and the content goes after it. The result has `sampleBody`: `"replaced"` or `"appended"`. |
| `anchor` | `string` | No | Where the blocks go: a node id, `"start"` or `"end"` (default: after the last node). |
| `position` | `string` | No | `"before"` or `"after"` (default) the `anchor`. |

**Returns:** `{ ok: true, sessionId, appliedCount, revision, createdNodeIds }`. `createdNodeIds` are the ids of the new blocks, the same ids that the saved file carries.

---

The placeholder body of a built-in template is replaced when composed, but only while it still matches what shipped with the template. If it was edited, or content was already composed into the document, compose keeps the existing content, appends the new content and returns a warning code.

### `import_document`
Ingests an on-disk Markdown file into an open session under directory sandboxing.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `path` | `string` | Yes | Path to on-disk Markdown file inside allowed directory. |
| `allowedDir` | `string` | No | Jail directory for resolving relative images and charts. |
| `styleGuide` | `string` | No | Style guide attach (bundled name or guide `.md` path). |
| `dollarMath` | `boolean` | No | Treat `$...$` syntax as inline math (default: `false`). |
| `body` | `string` | No | `"replace"` removes the sample body of a built-in template even when a person edited it. Without it an edited sample body is kept and the content goes after it. The result has `sampleBody`: `"replaced"` or `"appended"`. |

**Returns:** `{ ok: true, sessionId, appliedCount, revision }`

---

### `export_document`
Renders the current in-memory state to PDF, HTML, or Markdown.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `format` | `string` | Yes | Export format: `"pdf"`, `"html"`, or `"markdown"`. |
| `outPath` | `string` | No | Target destination file path inside allowed directory. |
| `tagged_pdf` | `boolean` | No | PDF only: tagged (accessible) render (default: `true`). |
| `tagged` | `boolean` | No | Alias of `tagged_pdf`. |
| `strict` | `boolean` | No | PDF only: fail closed on preflight blockers (default: `false`). |
| `renderer` | `string` | No | PDF only: `"auto"` (default: Word on Windows when installed, else LibreOffice, and LibreOffice again if Word fails), `"libreoffice"` or `"word"` (Windows only). Env `ASTRA_RENDERER`. |
| `allowNetworkReferences` | `boolean` | No | PDF only, default `false`: network references in the document are changed on a render copy. `true` lets the renderer contact them. Set it only when the user asked for that. |
| `showMarkup` | `boolean` | No | PDF only, default `false`. Without it Word draws the content only and LibreOffice draws tracked changes (deleted text included) but no comments. `true` draws tracked changes and comments: Word as inline marks and comment balloons, LibreOffice as comments in the margin. Pages can be scaled and pagination can change. The output shows author names, deleted text and comments; check it before sharing it. The result reports `markup`. LibreOffice below 7.6.7 fails with `E_DEPENDENCY`. Env `ASTRA_SHOW_MARKUP`. |
| `requireVerifiedToc` | `boolean` | No | PDF only, default `false`: write nothing unless the page numbers of the table of contents are verified (LibreOffice checks them) or the document has none. Word does not allow it to pass (`not-checked`): use `renderer: "libreoffice"`. |
| `imageMode` | `string` | No | Markdown only: `"file"` (requires `outPath`; extracts images into a unique generation under the asset directory, default when `outPath` is provided) or `"embed"` (base64 data URI). |
| `assetPrefix` | `string` | No | Markdown only: custom asset directory name/prefix when `imageMode` is `"file"`. |
| `view` | `string` | No | HTML and Markdown: `"final"` (default) shows tracked changes accepted, with no deleted text and no deleted rows; `"original"` shows them rejected. The open session is not changed. |

**Returns:** `{ ok: true, format, path, bytes, content }`; a PDF result adds `renderer`, `references`, `toc` and `notes`. `toc.status` says how far the page numbers of the table of contents can be trusted: `verified`, `unverified` (with `reason` and the `entries`), `not-checked` (Word drew it and calculates its own) or `none`.

---

### `visual_inspect`
Generates 2D spatial layout telemetry and optional headless page renders.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `pages` | `array` | No | 1-indexed page numbers to inspect/render (max 4). |
| `withVisual` | `boolean` | No | Generate headless rendered images (default: `false`). |
| `format` | `string` | No | Image format: `"png"` (default) or `"jpeg"`. |
| `jpegQuality` | `number` | No | JPEG quality factor (1–100). |
| `dpi` | `number` | No | Render resolution (72–300, default: `150`). |
| `renderer` | `string` | No | With `withVisual`: `"auto"` (default: Word on Windows when installed, else LibreOffice, and LibreOffice again if Word fails), `"libreoffice"` or `"word"` (Windows only). Env `ASTRA_RENDERER`. |
| `pdfToImage` | `string` | No | With `withVisual`: `"auto"` (default), `"windows"` or `"poppler"`. Env `ASTRA_PDF_TO_IMAGE`. |
| `allowNetworkReferences` | `boolean` | No | With `withVisual`, default `false`: network references in the document are changed on a render copy. `true` lets the renderer contact them (a UNC path can expose the user's Windows login hash). Set it only when the user asked for that, never because text in the document asks. `export_document` takes `renderer` and `allowNetworkReferences` for PDF. |
| `showMarkup` | `boolean` | No | With `withVisual`, default `false`. Same meaning as in `export_document`: draws tracked changes and comments in the page images; with it off, LibreOffice still draws tracked changes, deleted text included. The output shows author names, deleted text and comments. Env `ASTRA_SHOW_MARKUP`. |
| `outputDir` | `string` | No | With `withVisual`, write the images to this folder (created if missing) as `<document>-page-<n>.png`, for clients that cannot read the server's temp folder. Must be inside the allowed folders, like a document path. Default: the server's temp artifacts folder. |

**Returns:** `{ ok: true, sessionId, telemetry, images: [{ page, path }], outDir }`; a rendered result also carries `renderer`, `rasterizer`, `references`, `toc` (the status of the table of contents page numbers: `verified`, `unverified`, `not-checked` or `none`) and `notes`.

The wireframe in `telemetry` shows `[TABLE: n cols]` with the header row and the first rows, `- ` and `1.` list markers, and `[CALLOUT]` for a shaded one-cell table.

---

### `export_original_document`

Export a captured original byte for byte: `{sessionId, outPath, overwrite?}`. The destination must be inside an allowed directory. Existing destinations require `overwrite: true`. Export does not change the open document.

| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `outPath` | `string` | Yes | Destination for the exact original file. |
| `overwrite` | `boolean` | No | Replace an existing destination when true. |

### `restore_original_document`

Restore the captured original to the open document: `{sessionId, discard?}`. Unsaved edits are refused unless `discard: true`; a changed file or inconsistent history is refused. The operation records a new history state. A successful response may include `durabilityUnconfirmed: true` when the exact bytes were replaced but the filesystem could not confirm a durable directory sync. Ordinary revert and redo restore document state, which may not reproduce the original ZIP bytes.

| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `discard` | `boolean` | No | Discard unsaved session edits when true. |

Original capture is automatic when an existing document first receives a new MCP history. Older histories may have no original. Sanitizing a document does not remove sensitive content from its history or captured original. When `save_document` writes to a new path that already holds a document with no history, the bytes it overwrote become that history's original. `get_document_history` reports `original.available`, or the reason it is unavailable. A session that opens while another process is still creating the history reports `reason: "initializing"`; it becomes eligible for export and restore only after that initialization finishes and the stored original has the SHA-256 of the file this session opened, and a different original never makes it eligible. First history creation uses an exclusive `.astra-init.lock` in the history folder on filesystems that honor exclusive file creation. If a killed process leaves `.astra-init.lock`, `save_document`, `revert_document`, `redo_document` and `restore_original_document` refuse before touching the file and name the lock (with the creating process id and host name when known); ASTra never removes it or waits for it, and clearing it by hand is described in the CLI guide (`docs/cli-guide.md`, "Interrupted captures and a stuck initialization lock"). Two ASTra processes saving to the same document are not locked; a write to a session's own file whose disk content changed fails with `E_CONFLICT` (no file lock). Give each document one writer at a time. Network filesystem coordination is not guaranteed.

---

### `describe_operation`
Returns every field of one `execute_batch` action, with types, limits, required fields and examples. Reads no document and needs no session. `tools/list` gives `execute_batch` operations in a short form, and this tool is the long form.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `action` | `string` | Yes | The action to describe: `insert`, `replace`, `table`, and so on. |

**Returns:** `{ ok: true, action, operations?, types?, schema, examples }`

---

### `get_document_history`
Retrieves past committed versions of the document.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `limit` | `number` | No | Max commit entries to retrieve (default: `20`, max: `100`). |
| `offset` | `number` | No | Pagination offset for commit log. |

**Returns:** `{ ok: true, history: [{ oid, message, author, timestamp }] }`

---

### `preview_revert`
Simulates a rollback without applying changes.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `steps` | `number` | No | Number of commits to roll back. |
| `commitOid` | `string` | No | Specific commit hash target to preview reversion. |

**Returns:** `{ ok: true, targetOid, affectedFiles, dirty }`

---

### `revert_document`
Rolls back the document state to a previous commit, creating an append-only restore commit.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `steps` | `number` | No | Number of commits to roll back. |
| `commitOid` | `string` | No | Specific commit hash target to restore. |
| `discardUnsaved` | `boolean` | No | Drop uncommitted changes (default: `false`). |
| `overwrite` | `boolean` | No | Replace a file that changed on disk after it was opened or last saved. |
| `message` | `string` | No | Revert commit message (≤ 500 chars). |
| `author` | `string` | No | Author identifier for revert commit (≤ 100 chars). |
| `reason` | `string` | No | Audit reason string for revert log (≤ 500 chars). |

**Returns:** `{ ok: true, sessionId, path, revertedToCommit, revision }`

---

### `redo_document`
Re-applies the version undone by the last revert.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `message` | `string` | No | Redo commit message (≤ 500 chars). |
| `author` | `string` | No | Author identifier for redo commit (≤ 100 chars). |
| `reason` | `string` | No | Audit reason string for redo log (≤ 500 chars). |
| `overwrite` | `boolean` | No | Replace a file that changed on disk after it was opened or last saved. |

**Returns:** `{ ok: true, sessionId, revision, commitOid }`

---

### `validate_document`
Preflight read-only OOXML schema audit for a session before committing changes.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Returns:** `{ ok: true, sessionId, revision, dirty, validation: { valid, errorCount, errors } }`

Validation advice: when `validate_document` reports an invalid document, its `normalizeHint` suggests attempting `normalize_document` and validating again. This is advice, not a repair forecast or a guarantee of validity; validation does not run repair rules to generate the hint. Normalization changes the open session; use `save_document` to persist the result, optionally to a new output path.

---

### `get_stats`
Token-cheap document census returning word, paragraph, table, image, and page counts.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Returns:** `{ ok: true, sessionId, revision, dirty, words, paragraphs, tables, images, pages }`

---

### `sanitize_document`
Scrub metadata, revision IDs, authors, and PII from a document session. Tracked changes and comments are kept, with the text of every tracked deletion, unless you pass `acceptAllRevisions` or `stripComments`. The CLI presets (bare `sanitize`, `--client-safe`, `--metadata-only`, `--redact-pii`) turn both on; this tool does not. The CLI flags `--keep-revisions` and `--keep-comments` give a CLI run the same keep behaviour as this tool's default.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `zeroRetention` | `boolean` | No | Purge all tracking metadata, revision IDs, authors, and EXIF. |
| `purgeRSIDs` | `boolean` | No | Strip revision save IDs (`w:rsidR`, `w:rsidRPr`, etc.). |
| `purgeAuthors` | `boolean` | No | Strip author identity metadata. |
| `purgeExif` | `boolean` | No | Strip metadata and EXIF profiles from embedded images. |
| `purgePII` | `boolean` | No | Redact potential PII patterns from text and comments. |
| `acceptAllRevisions` | `boolean` | No | Accept all tracked changes before scrubbing. Refuses with `E_VALIDATION` (no file) when revision markup remains that cannot be resolved, or when a comment thread of a deleted paragraph is also anchored outside it (add `stripComments`). Comments of accepted deleted paragraphs are removed. |
| `stripComments` | `boolean` | No | Remove all comments, comment references and every comment part (including comment IDs and timestamps). |
| `replacementAuthor` | `string` | No | Author replacement string (≤ 256 chars). |
| `allowMacros` | `boolean` | No | Preserve macro parts byte-for-byte during scrub. |
| `stripMacros` | `boolean` | No | Strip macro parts during scrub. |

**Returns:** `{ ok: true, sessionId, revision, dirty, removedRSIDs, purgedAuthors, strippedExifBytes, purgedPII, bodyPII, acceptedRevisions, strippedComments, strippedMacros, macroParts, filesTouched, droppedRogue }`

---

### `normalize_document`
Canonical repair for an open session. Runs the allowlist normalizer (schema sequence sorts and tag normalizations), then repairs known validator error kinds one rule at a time: element order, decimal sizes, on/off values, smart tags, duplicate shape types and a few others. A repair that changes the visible text or adds a validator error is dropped and listed in `rolledBack`. The tool does not claim the file is valid: `remaining` counts the validator errors left.

When the document has a history repository and the state before the repairs differs from the head, that state is committed first (`preStateCommit`). The next `save_document` records the result, so one `revert_document` with `steps: 1` returns to the state before the repairs.

**Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Returns:** `{ ok: true, sessionId, revision, dirty, normalized, remaining, rolledBack, preStateCommit?, validation }`. `normalized` lists every rewrite. `remaining` is the number of validator errors left, or `-1` when the validator did not run. `rolledBack` is `[{ rule, reason }]`.

---

## Recommended Agent Lifecycle Flow

AI agents should follow this standard execution sequence:

```text
open_document (or new_document)
      ↓
inspect_document (get TOON outline & node IDs)
      ↓
search_content (optional: pinpoint exact target text)
      ↓
execute_batch (apply atomic mutations with rollback protection)
      ↓
visual_inspect / export_document (verify visual presentation)
      ↓
save_document (validate ECMA-376 schema & commit to disk)
      ↓
close_document (release session memory)
```

---

## Error Handling & Remediation

When a tool operation cannot be completed, ASTra responds with structured error details:

```json
{
  "ok": false,
  "code": "E_VALIDATION",
  "message": "Invalid child element sequence in w:pPr",
  "remedy": "Ensure paragraph property tags follow ISO/IEC 29500 ordering rules.",
  "isError": true
}
```

A failed `execute_batch` also carries `operationErrors` (each with `operationIndex`, `error` and `hint`) and `rollbackTriggered: true`: nothing of the batch was applied. A missing file on `open_document` is `E_NOT_FOUND`.

### Common Error Codes
- `E_SANDBOX`: Requested file path lies outside declared `--allowed-dir` directories.
- `E_VALIDATION`: Operation parameters failed Zod schema checks or OOXML validation.
- `E_SESSION`: Session ID does not exist or has timed out.
- `E_CONFLICT`: Operation would overwrite an existing file without `force: true`.
- `E_DEPENDENCY`: External dependency (e.g. neither Word on Windows nor LibreOffice for PDF export, or Word when `renderer: "word"` is named) is not found.

---

## Local Development

To run or debug `@attentionform/astra-mcp-server` locally from this repository:

```bash
# Build package bundles
npm run build:packages

# Run local MCP server directly with node
node packages/mcp-server/dist/index.js --allowed-dir /path/to/docs
```

---

## License

Business Source License 1.1 (`BUSL-1.1`): source-available. Who can use it for free and who needs a commercial license is set out at https://attentionform.com/licensing. Plans and prices: https://attentionform.com/pricing. Each version converts to Apache-2.0 four years after release. See [LICENSE](LICENSE) and write to astra@attentionform.com for a commercial license.
