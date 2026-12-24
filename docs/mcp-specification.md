# ASTra MCP Server Specification

The official Model Context Protocol (MCP) reference for ASTra.

ASTra exposes **22 tools** over standard input/output (`stdio`, using JSON-RPC). They let AI agents and developer tools inspect, search, edit, export and keep a history of Microsoft Word (`.docx`) documents. Every save is checked against the document schema first, and a batch of edits is applied all-or-nothing.

---

## Table of Contents

1. [Quick Client Integration](#1-quick-client-integration)
2. [Security & Sandboxing Model](#2-security--sandboxing-model)
3. [The Standard Agent Workflow](#3-the-standard-agent-workflow)
4. [Complete 22-Tool Reference](#4-complete-22-tool-reference)
   - [Document Management](#41-document-management)
   - [Inspection & Query](#42-inspection--query)
   - [Mutation & Composition](#43-mutation--composition)
   - [Export & Visual Telemetry](#44-export--visual-telemetry)
   - [History & Time-Travel](#45-history--time-travel)
   - [Document Audit & Maintenance](#46-document-audit--maintenance)
5. [TOON Grammar & Flag Legend](#5-toon-grammar--flag-legend)
6. [ECMA-376 Units & Formatting Reference](#6-ecma-376-units--formatting-reference)
7. [Error Taxonomy & Remediation](#7-error-taxonomy--remediation)

---

## 1. Quick Client Integration

Connect ASTra to an AI client that supports MCP servers:

### Claude Desktop
Add ASTra to your Claude Desktop configuration file:
- **macOS:** `~/Library/Application Support/Claude/claude_desktop_config.json`
- **Windows:** `%APPDATA%\Claude\claude_desktop_config.json`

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

### Cursor IDE
Add to `.cursor/mcp.json` in your workspace root:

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

### Windsurf & Cline
- **Command:** `npx`
- **Args:** `["-y", "@attentionform/astra-mcp-server", "--allowed-dir", "/path/to/documents"]`

---

## 2. Security & Sandboxing Model

ASTra restricts the server to the folders you name, so an AI client cannot read or write other files on your computer. If a path is outside those folders, the request is refused and nothing happens:

- **Directory Allowlist:** The server will only read or write files located inside directories explicitly declared via `--allowed-dir <path>` (repeatable) or the `ASTRA_EXTRA_DOC_ROOTS` environment variable. The named folders are the whole boundary: the system temp folder is not added. A symbolic link at or above a named folder is followed; a link below it that points outside it is refused.

  When no folders are named, the default roots are `./documents`, `./documents/Drafts`, the system temporary directory, and its `ASTra` subdirectory. The startup line reports the active roots.
- **Path Canonicalization:** All incoming file paths are resolved to their real canonical paths. Path traversal attempts (e.g. `../../etc/passwd` or hidden directory symlinks) are caught and refused with error code `E_SANDBOX`.
- **Absolute Paths Required:** Because clients often spawn the MCP server from disparate working directories, `--allowed-dir` must always be an absolute path and must exist prior to server launch.

### 2.1 Behavior Shared by the CLI and the MCP Server

- **One sanitize rule:** the command line, `sanitize_document` and both SDKs remove and keep the same things by the same choices.
- **Invalid input is refused up front:** Both `sanitize_document` and PDF `export_document` refuse invalid or schema-corrupted input upfront with `E_VALIDATION`. Documents that fail schema validation are never scrubbed or exported.
- **A save never adds a validation error:** Saving is refused with `E_VALIDATION`, and the original file on disk is left untouched, when the result has a schema (ISO/IEC 29500) validation error that the file did not already have. A file that already had validator errors can be opened and saved as long as the save adds none. Strict mode (`strict` / `--strict-validation` / `ASTRA_STRICT_VALIDATION=1` on the MCP server, `--strict` on the CLI) refuses every save while the result still has validator errors.
- **Spacing and indent units:** `spacingBefore`, `spacingAfter`, `indentLeft`, `indentRight`, `indentFirstLine` and `indentHanging` are in twips (20 per point, so `240` is 12 pt). A string in points such as `"12pt"` is accepted and converted; any other unit is refused. `lineSpacing` is a separate unit, in 240ths of a line (`240` = single, `360` = 1.5).
- **Table header bold:** `insert` with `type:'table'` makes the header row bold by default. Pass `headerBold:false` (flat or in `params`) to turn it off, or set `- Header Bold: false` under `## Tables` in a style guide. An explicit value beats the guide.
- **Unknown settings are refused:** An operation that carries a setting it does not read, for example `bold` inside `params` of a table `updateCell`, is refused with `E_VALIDATION` before anything is applied. The message names the setting and the ones the operation accepts: `unknown parameter "bold" for table updateCell; allowed: …`.
- **Style operation validation:** A `style` operation in `execute_batch` must set at least one style property, and border configurations read only `style`, `sz`, and `color`. Submitting a style operation without properties or with unrecognized attributes is refused with `E_VALIDATION`.
- **History safety check:** History tools (`get_document_history`, `preview_revert`, `revert_document`, `redo_document`) strictly refuse any history directory whose `.git` entry is a redirect file with error code `E_IO`.
- **Batch execution semantics & session node IDs:** A batch is all or nothing. If an operation fails, the whole batch is rolled back and the in-memory document is as before, whether it ran in the order given (the default) or with `sequential: false`. Take node IDs from a fresh `inspect_document` or `search_content` call, or from `createdNodeIds`. A new paragraph or table has the id that the saved file gives it, so the id from one call still works after saving and reopening. An id that you chose yourself (`id` on an operation) lasts only for the session. Ids survive a failed batch, a dry run and a failed single operation (ids and versions are restored; if they cannot be, the error says so). The first section is `sec_root`; every other one is `sec_` and the paragraph id of the break that starts it (`sec_3F2A9C1B`), so the id stays when sections are added or removed above it.
- **Equations & inline math options:** Equation accents and inline math options (`dollarMath: true` on markdown composition): `$...$` syntax is treated as inline math only when `dollarMath` is explicitly enabled; display equations (`$$...$$`), standard LaTeX inline delimiters (`\(...\)`), and equation accents are always parsed and compiled into native Office Math.

---

## 3. The Standard Agent Workflow

Autonomous agents should interact with documents through this canonical lifecycle:

```text
1. open_document (or new_document)
   └── Returns sessionId and initial document structure summary.

2. inspect_document
   └── Emits Token-Optimized Outline Notation (TOON) and node IDs (data-astra-id).

3. search_content (Optional)
   └── Pinpoints exact text occurrences and returns target node IDs.

4. execute_batch (or compose_document)
   └── Executes atomic array of operations with transactional rollback on error.

5. visual_inspect / export_document (Optional, recommended after layout changes)
   └── Verifies layout telemetry, renders page images, or exports to PDF/Markdown. A renderer is not required for ASTra to work, but looking at the page is how an agent finds overflow, a blank last page, a table that is too wide or a margin that does not suit the content. Render after creating a document or changing paper size, margins, columns or layout.

6. save_document
   └── Runs ECMA-376 pre-write schema validation gate and commits changes to disk.

7. close_document
   └── Drops the in-memory session and releases its memory.
```

---

## 4. Complete 22-Tool Reference

### 4.1 Document Management

#### `open_document`
Opens an existing `.docx` file into an isolated in-memory editing session.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `path` | `string` | Yes | Absolute path to the `.docx` document. |
| `sessionId` | `string` | No | Do not send it. The server mints session ids and refuses one from the client with `E_VALIDATION`, unless it was started with `--allow-client-session-ids` (for tests). |
| `summaryOnly` | `boolean` | No | The default and `true` return the compact summary; `false` returns the full structural summary including styles XML. |
| `allowMacros` | `boolean` | No | Preserve macro/VBA project parts byte-for-byte. |
| `stripMacros` | `boolean` | No | Automatically strip macro parts upon loading. |
| `author` | `string` | No | Default author (≤ 128 chars) for tracked changes and comments in this session that do not name one. Falls back to the server's `ASTRA_AUTHOR`, then `ASTra`. An operation's own `author` always wins. Not the version-history author of `save_document`. |
| `validationTimeoutMs` | `number` | No | How long the open waits for the validator, in milliseconds (0–600000). `0` skips the check. Default: the server setting (`--open-validation-timeout` or `ASTRA_OPEN_VALIDATION_TIMEOUT_MS`), else 5000. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_9a8b7c6d-5e4f-3a2b-1c0d-e9f8a7b6c5d4",
  "revision": 1,
  "summary": {
    "summaryOnly": true,
    "counts": {"nodes": 42, "sections": 1, "headers": 0, "footers": 0, "charts": 0},
    "headers": [], "footers": [], "chartIds": [], "hasTrackedChanges": false
  },
  "evicted": []
}
```

**Package notes.** When the open changed something in memory or the package is digitally signed, the response also carries `packageNotes`: `{ canonicalised: [{ part, from: [...], to: [...] }], signed: boolean, warnings: [...] }`. The field is absent for an unsigned package that needed no rewrite, so those responses are unchanged.

- *Namespace prefixes.* OOXML lets a file choose its own prefixes (`x:` for WordprocessingML, a default namespace, `ww14:` for the 2010 extensions). ASTra reads and writes the usual ones, so at open it rewrites the prefixes of these namespaces to the usual ones in memory: `w`, `r`, `wp`, `a`, `pic`, `m`, `mc`, `v`, `o`, `w10`, `w14`, `w15`. Every original declaration is kept and the usual one is added beside it, and each rewritten part is compared with the original (same elements, attributes and values, every binding in scope still in scope) before it is used. `from` and `to` list the renames pair by pair. Saving writes the usual prefixes; reopening a saved file reports nothing more. Namespaces outside the table (for example the chart namespace `c`) are not renamed.
- *What is refused.* A part that cannot be rewritten safely stops the open with `E_VALIDATION` and changes nothing: two namespaces that need the same usual prefix in one scope, an undeclared prefix, a document type declaration, or a UTF-16 part that needs a rewrite. The remedy is to open the file in Word and save it again.
- *Values that name prefixes.* Only the `mc:` lists (`Ignorable`, `MustUnderstand`, `ProcessContent`, `PreserveElements`, `PreserveAttributes`, and `Requires` on `mc:Choice`) are rewritten. Any other value that holds a qualified name (for example `xsi:type`) is left as written and keeps resolving because the original declaration stays.
- *Charts.* Chart editing is tested with a chart part and a drawing that use other prefixes than the usual ones for the combinations in `tests/unit/chart-contract-prefixed.test.ts`; a combination outside those is not promised.
- *Signed packages.* A package with parts under `_xmlsignatures/` opens and edits without an acknowledgement. `signed` is true and the warning "This package is digitally signed. Saving it changes signed parts and invalidates the signature." is returned (and printed by the command line) whether or not a prefix was rewritten.
- *Sanitize.* `sanitize` rewrites every `word/*.xml` part (glossary parts included) first and then checks that nothing it promised to remove is left; a tracked change that its report does not list stops the run with `E_VALIDATION` and nothing is written.

---

#### `new_document`
Creates a fresh `.docx` file from a verified ECMA-376 template and opens it into a session.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `outPath` | `string` | No | Target destination file path inside an allowed directory. Without it the document is made in memory, and `save_document` needs an `outPath`. |
| `template` | `string` | No | Template type: `"blank"` (default), `"report"`, `"memo"`, `"letter"`, `"proposal"`, `"invoice"`, `"technical-spec"`, `"research-paper"`, `"research-paper-two-column"`, `"novel"` or `"newsletter"`; or the path of a Word file (`.docx`, `.dotx`, `.docm`, `.dotm`) inside an allowed directory, read with the same jail as `open_document` and never written. The new document keeps the styles, margins, headers and colours of the file, Markdown composed onto it is appended after its content (the result carries `TEMPLATE_CUSTOM`), and a destination equal to the file is refused. A `template` that is neither a name nor a file is refused with the closest name. |
| `variables` | `object` | No | Values for the variables of a Markdown template (`template` then ends in `.md`): front matter names the base (`template:`), the guide (`style-guide:`) and variables with defaults, the body uses them as `{{name}}`. A variable without a value is left as a placeholder `[name]` and listed in `placeholdersRemaining`. |
| `page` | `object` | No | The page of the new document: `{ size, orientation, margins }`. `size` is a paper name (Letter by default; Legal, Tabloid, Executive, Statement, Folio, A3, A4, A5, A6, B4, B5, B6), a size string such as `"148x210mm"` or `"6x9in"`, or `{ width, height }`; each side is 1 in to 22 in. `orientation` is `portrait` or `landscape`. `margins` is one length (`"20mm"`) or `{ top, bottom, left, right, header, footer, gutter }`. Lengths are twips or strings with a unit (`mm`, `cm`, `in`, `pt`). The template is built for that page. A page that cannot be laid out (text narrower than 0.75 in or lower than 0.5 in; too narrow for the invoice or proposal tables) is refused with `E_VALIDATION`; a page that suits another template better returns `warnings`. The old `pageSize` option was replaced by `page.size` and is refused. |
| `stripMacros` | `boolean` | No | For a template file with macros (`.dotm`, `.docm`): remove them and make a plain document. Without it such a file is refused naming the parts. This tool writes `.docx` only, so it cannot keep macros; `astra create --allow-macros` does. |
| `force` | `boolean` | No | Overwrite file if it already exists (default: `false`). |
| `styleGuide` | `string` | No | Bundled guide name or guide `.md` path to attach. |
| `author` | `string` | No | Default author (≤ 128 chars) for tracked changes and comments in this session that do not name one. Falls back to the server's `ASTRA_AUTHOR`, then `ASTra`. An operation's own `author` always wins. Not the version-history author of `save_document`. |
| `sessionId` | `string` | No | Do not send it; the same rule as in `open_document`. |

**Success Response:**
```json
{
  "ok": true,
  "path": "/path/to/documents/quarterly_review.docx",
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 1,
  "template": "report",
  "bytes": 28410
}
```

---

#### `save_document`
Runs pre-write ECMA-376 schema validation and commits all modified XML parts to disk. Also records an append-only commit in local history (`.astra/`).

**A file changed outside the session** (by another program, a person or another agent) is not overwritten: the save fails with `E_CONFLICT` and writes nothing. Close and open the file again, save to another file with `outPath`, or pass `overwrite: true`; what is replaced is first recorded as a version in the file's history, when it can be read as a document. `revert_document` and `redo_document` do the same. The file is not locked, so a change made in the instant of the write is not seen.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `outPath` | `string` | No | Save destination (defaults to original session path). |
| `message` | `string` | No | Summary message for version history (≤ 500 chars). |
| `author` | `string` | No | Author name for version history (≤ 100 chars). |
| `allowMacros` | `boolean` | No | Explicit macro policy to keep macros on save. |
| `stripMacros` | `boolean` | No | Explicit macro policy to strip macros on save. |
| `strict` | `boolean` | No | Refuse a save with any validator errors, including errors already present when opened. Defaults to the server setting. |
| `copy` | `boolean` | No | Write a copy to `outPath`, as Word's Save a Copy. The session keeps its own file, its unsaved changes and its history, and nothing is committed; the result has `copy: true` and no `commitId`. Needs an `outPath` other than the document's own file. |
| `overwrite` | `boolean` | No | Write even when the document's own file changed on disk after it was opened or last saved. |

The default save policy permits an already-invalid file when no additional normalized error signatures are detected; the `validation` result reports tolerated errors. Strict mode can be enabled per call, by `--strict-validation`, or by `ASTRA_STRICT_VALIDATION=1`. The comparison counts errors by normalized signature, so fixing one error and introducing another with the same signature within one save can be missed; strict mode refuses both.

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "path": "/path/to/documents/quarterly_review.docx",
  "revision": 3,
  "commitId": "8f3b2a1c9e8d7c6b5a4f3e2d1c0b9a8f7e6d5c4b"
}
```

---

#### `close_document`
Closes the active session and releases memory. A dirty close warns instead of silently discarding:
the success envelope carries `dirty` plus `discardedRevisions` and, when dirty, a `warning`
naming the discarded unsaved revision count. Save first when the warning matters.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "dirty": true,
  "discardedRevisions": 2,
  "warning": "close_document discarded 2 revision(s) of edits that were not saved to the file of the session (a save with copy:true keeps them in the copy only). To change the file itself, save via save_document without copy before closing."
}
```
(A clean close returns `"dirty": false, "discardedRevisions": 0` with no `warning`.)

---

### 4.2 Inspection & Query

#### `inspect_document`
Returns document structure using Token-Optimized Outline Notation (TOON). Which control to use to read less is in [Reading a document cheaply](reading-documents.md).

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `fidelity` | `string` | No | `"outline"` (headings only), `"compact"`, `"standard"` (default), or `"full"`. With `"outline"`, `rowCount` and `totalNodes` count heading rows, and the response adds `outline` (`headings`, `nodes`, `tables`, `images`, `words` for the whole document). `aroundNode` on a node that is not a heading shows the heading above it and reports it as `aroundResolvedTo` (`null` before the first heading, with a `note`). |
| `sectionId` | `string` | No | Filter output to a specific section ID. |
| `maxTextLength` | `number` | No | Truncate run text at character limit. |
| `offset` | `number` | No | Pagination start row for document nodes only (default: 0). An offset past the last node is rejected with `E_VALIDATION`, with or without `include`. |
| `limit` | `number` | No | Maximum node rows to return (default: 50, max: 200). |
| `aroundNode` | `string` | No | Node ID to center the inspection window around. |
| `window` | `number` | No | Half-width of rows around `aroundNode` (default: 5). |
| `maxTokens` | `number` | No | Cap output on a clean row boundary (200–8000 tokens). |
| `include` | `string[]` | No | Any of `"comments"`, `"revisions"` and `"placeholders"`. The first two add review records. `"placeholders"` lists every place that is left to fill. |
| `reviewOffset` | `number` | No | Start record for the `include` lists (default: 0). |
| `reviewLimit` | `number` | No | Records per review list (default: 50). The schema accepts 1–200, but a call returns at most 50; a value above 200 is refused. |
| `commentId` | `number` | No | Requires `include:["comments"]`; return that comment and its replies in full. |
| `revisionId` | `number` | No | Requires `include:["revisions"]`; return the change that holds a revision element with that ID, with its full text, and report ambiguity when two changes share it. |

A document with placeholders always carries `placeholders: { count, names: [{ name, places }] }`; with `include:["placeholders"]` it also has `places`, one entry for each place with its `target`. The field is absent when nothing is left to fill.

Review lists page with `reviewOffset` and `reviewLimit`, independently of the node window set by `offset` and `limit`. They return at most 50 records and include `nextOffset` when more are available. A `commentId` without `include:["comments"]`, or a `revisionId` without `include:["revisions"]`, is rejected. Comment previews are capped at 200 characters and revision previews at 60; the targeted read returns full text.

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 1,
  "dirty": false,
  "fidelity": "compact",
  "palette": {
    "availableStyles": ["Normal", "Title", "Heading1", "TableGrid"],
    "brandColors": ["1B2430", "1F3A5F"],
    "primaryFont": "Calibri",
    "headingStyles": ["Heading1"]
  },
  "metadata": { "title": "Q3 Executive Financial Performance Report" },
  "pendingNormalizations": [],
  "toonText": "ID | V | Path | Header | Style | Text | Flags\n--- | --- | --- | --- | --- | --- | ---\n6C54C7A6 | 1 | Root |  | Title | Q3 Executive Financial Performance Report | \n3FC95CAC | 1 | Root |  | Heading1 | 1. Executive Summary | ",
  "rowCount": 2,
  "totalNodes": 2,
  "returnedNodes": 2,
  "offset": 0,
  "limit": 2,
  "hasMore": false,
  "nextOffset": null,
  "truncated": false
}
```

The response also carries `page` (and `pageBySection` when sections differ) and, when the document has headers or footers, `headersAndFooters`.

---

#### `search_content`
Fast text search across paragraphs, table cells, and runs.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `query` | `string` | Yes | Search query string (1–500 characters). |
| `regex` | `boolean` | No | Enable regular expression search (default: `false`). |
| `scope` | `string` | No | `"body"` (default: everything except comments, so headers, footers, notes, charts and equations too), `"comments"`, or `"all"`. Comment matches use IDs such as `comment:0`; comment operations accept `comment:0` and `0` alike. |
| `caseSensitive` | `boolean` | No | Match upper and lower case exactly (default: `false`). |
| `section` | `string` | No | Keep only hits below a heading whose text holds this text (1–200 characters). |
| `includeDeleted` | `boolean` | No | Also read text that a tracked change deleted (default: `false`). Such a hit says `"revision": "deleted"`. |
| `offset` | `number` | No | Number of hits to skip (default: 0). |
| `limit` | `number` | No | Hits per page (1–200, default: 50). |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "total": 2,
  "matches": [
    {
      "id": "3FC95CAC",
      "part": "word/document.xml",
      "kind": "paragraph",
      "headingPath": ["1. Executive Summary"],
      "preview": "North led the quarter.",
      "match": { "start": 0, "end": 5 }
    },
    {
      "id": "t_3F2A9C1B",
      "cell": "t_3F2A9C1B:r3c1",
      "part": "word/document.xml",
      "kind": "cell",
      "headingPath": ["1. Executive Summary"],
      "preview": "North",
      "match": { "start": 0, "end": 5 }
    }
  ]
}
```

A table hit is one hit for each cell paragraph that holds the match. It has `id` (the table) and `cell` (the address of the paragraph, such as `t_3F2A9C1B:r3c1`, or `t_3F2A9C1B:r3c1:p2` when the cell has several paragraphs). Pass `cell` as the `target` of an edit (see **Table cells** under `execute_batch`).

`total` counts all hits. A page holds 50 of them unless `limit` says otherwise. When more exist the response carries `nextOffset`; pass it as `offset` to read the next page. A plain-text query that looks like a regular expression also gets a `hint` about `regex: true`.

---

### 4.3 Mutation & Composition

#### `execute_batch`

> **Schema note.** The published JSON Schema lists each operation in a short form: an object with an `action` and the common fields, and `additionalProperties: true`, because the other fields depend on the action (`describe_operation` gives them). A call is checked against the full schema, so an unknown field is still refused (see [Error Taxonomy](#7-error-taxonomy--remediation) for the form of that answer). A provider's strict-schema mode (OpenAI `strict: true`) needs `additionalProperties: false` everywhere, so use the tool without strict mode.
Executes an atomic array of typed operations (1–500 ops) with schema validation and rollback on error.

**Width of an inserted table.** A table made by `insert` (or from a Markdown table) is as wide as the text area of its section, or of one text column when the section has columns. Its width is written in twips, the sum of its grid, and every cell carries its own width, as Word writes its own tables. With a percentage width or without cell widths, Word lays the table out with a grid of its own, and rows marked as inserted or deleted are drawn out of line with the others.

**Inline formatting in inserted table cells.** Cell strings accept inline Markdown: `**urgent**` makes bold text, `*note*` makes italic text, and `[site](https://example.com)` creates a link. Ordinary text such as `*.docx` and `5 * 2` stays literal. To display Markdown delimiters literally, escape each delimiter. For example, in a JSON operation, use `"rows": [["\\*\\*urgent\\*\\*"]]` to display `**urgent**` as unformatted text; each Markdown backslash is doubled for JSON. Backticks create code formatting.

**Table cells.** The paragraph in a table cell has no id of its own, so name it as `<tableId>:r<row>c<col>` (for example `t_3F2A9C1B:r3c2`). Rows and columns are 1-based, exactly as the `r1c1` grid in `inspect_document` prints them. A cell with several paragraphs needs `:p<n>` as well (`t_3F2A9C1B:r3c2:p2`); the error lists them. These actions accept a cell address as `target` or `anchor`: `replace`, `style`, `comment`, `clearFormat`, `namedStyle`, `hyperlink`, `bookmark`, `insert`, `footnote` and `endnote`. So do `image` with the operation `insert` or `replace`, and `field` with `insertRef`. Every other action refuses one and names the fix (the `table` action takes the table id with `rowIndex`/`colIndex`, numbered the same way, so `t_3F2A9C1B:r3c2` and `rowIndex: 3, colIndex: 2` are the same cell). Every row and column number in a table operation counts from 1: `rowIndex`, `colIndex`, `columnIndex`, `row`, `col`, `index`, `afterIndex` and `fromRow`/`toRow`/`fromCol`/`toCol`. Address the cell where a merge starts: a covered cell, or a column inside a `gridSpan`, is refused with the cell to use instead. `expectedVersion` checks the table's version, and each cell edit bumps it.

**Merged cells, rows and columns.** Table operations work on the grid you see in `inspect_document`: a column is a grid column, and a merged cell covers several of them. `mergeCells` moves the text of every cell in the range into the top-left cell as paragraphs, in reading order (empty cells add nothing), and keeps that cell's formatting. A range that cuts through a merged cell grows to include it, and the result names the range merged. `splitCell` takes `columns` and `rows`: with neither, a merged cell is split back into every cell it covers and a plain cell into two columns; the cell's width is divided equally, other rows keep their layout, and the paragraphs are shared out in order. `rows` on a vertically merged cell must divide the height of the merge; on a plain cell it adds rows. `addColumn` inserts a grid column: a merged cell the position falls in gets wider, and every other row gets a new cell formatted like its neighbour; the new column is `width` twips wide, or as wide as the column now at that position (the last column when adding at the end), the other columns keep their width and the table grows. A table that fitted its space (the text width, or the cell it is in) and would no longer fit is scaled instead: every column shrinks in proportion so the table is as wide as that space, a `width` that was asked for is kept, and the result says so in `warnings` (a width that leaves the other columns less than 20 twips is refused). A table that was already wider than its space is left to grow, and a table with a percentage width keeps its percentage. Word's automation lets the table grow in every case; this is a deliberate difference. `deleteColumn` narrows a merged cell that crosses the column and keeps its text. `setColumnWidths` takes one width per grid column. `addRow` continues a vertical merge only where the row below belongs to it, and `deleteRow` on the first row of a merge hands its text and the start of the merge to the next row. A merge left with one row or one column becomes a plain cell again. Operations refuse a range, count or index that does not fit, and say what does.

**Tabs, breaks and other characters.** The text of a paragraph includes its tabs (`\t`), line breaks (`\n`), page breaks (`\f`), column breaks (`\u000b`), non-breaking and optional hyphens (U+2011, U+00AD) and symbols. `inspect_document` writes tabs and breaks as these JSON escapes, so text copied into an operation means the same characters. `replace` and cell edits change only what differs: keep a tab or break in the new text and it stays where it is; leave it out and it is removed. Every operation that writes text turns these characters into the Word elements for them, and refuses other control characters. Pictures, footnote marks, comment anchors and bookmarks are not characters, so they are not part of the text you send and they keep their place. A paragraph that holds only a page or column break is shown as `[Page Break]`; `replace` keeps its break, writes the new text after it and says so in a warning.

**Numbers count from 1.** Every position you type or read counts from 1: table rows and columns (`rowIndex`, `colIndex`, `r1c1`), chart series (`trendline.seriesNumbers`, `style.series[].seriesNumber`), sections (`sectionIndex`), list levels (`level`, shown as `list:bullet:L1`; on `changeLevel`, `0` takes the paragraph out of the list), pages and heading levels. `offset` is the one exception: it is how many items to skip, so `0` starts at the beginning. Values the file format fixes, such as the raw `w:ilvl` or `c:idx` inside a document, stay zero-based and are converted for you.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `operations` | `array` | Yes | Array of canonical operation objects. |
| `sequential` | `boolean` | No | Apply in the order given (default: `true`). With `false` the operations run in a fixed order by kind, and every failure is reported. Either way, a batch with a failure changes nothing. |
| `dryRun` | `boolean` | No | Check the batch and report what it would change (`preview`), without changing the document, its revision or its history (default: `false`). |
| `styleGuide` | `string` | No | Bundled guide name or guide `.md` path, used for this batch only. Omitted: the guide of the session. |
| `allowedDir` | `string` | No | Folder that image `filePath` values are read from. Omitted: the folder of the open document. |

**Supported Operations (28 total):**
`insert`, `replace`, `delete`, `style`, `clearFormat`, `move`, `table`, `section`, `pageSetup`, `namedStyle`, `field`, `equation`, `list`, `headerFooter`, `chart`, `image`, `callout`, `footnote`, `endnote`, `watermark`, `pageBorder`, `coverPage`, `hyperlink`, `bookmark`, `comment`, `trackedChange`, `metadata`, `fill`.

`fill` gives the placeholders of the document their values: `{"action":"fill","values":{"client":"Acme","date":"12 December 2026"}}`. A name is the placeholder's slot, its whole label or its first words; `name@<id>` picks one place; a name in several places is refused unless `all:true`; an unknown name is refused with the names there are. One refused name fails the whole batch.

**Tracking an edit.** Every operation that changes content or formatting (all but `bookmark`, `comment`, `trackedChange` and `metadata`) takes `trackChanges`, `author` and `date`, at the top level or in `params`. `trackChanges: true` records the edit as a tracked change and `trackChanges: false` writes it untracked, whatever the document's own setting (`w:trackRevisions`) is; without it the document's setting decides. `author` and `date` stamp the revision; without them the session author (`open_document` `author`, then `ASTRA_AUTHOR`, then `ASTra`) and the current time are used. On `coverPage`, `author` and `date` are text of the cover page, so its revisions take the session author.

**Review operations.** `trackedChange` supports `acceptAll`, `rejectAll`, and selective `accept` or `reject` using exactly one of `ids`, `author`, or `target` (a node id or a table cell address). Changes are listed and resolved as Word lists them (see *Changes as Word lists them* below): any id of a change selects the whole change, as clicking in it and pressing Accept or Reject does in Word. `target` selects only the revisions inside that node, as selecting text first does in Word, so one cell of an inserted row or one paragraph of a longer insertion can be accepted or rejected alone; the mark that ends a cell of an inserted or deleted row stays with the row. A selection is resolved all or nothing, whether it is by ID, author or node: when one chosen revision cannot be resolved safely, nothing is written and the error names each blocker with its revision ID, kind, node and part, so the others can be resolved by ID. An ID that two changes share is ambiguous unless they are the two sides of a move; select by author or node instead. Tracked edits return `revisionIds` so the complete edit can be selected later. An edit that Word has no revision mark for (comment, bookmark, style definition, document properties, picture resize, wrap and alt text, chart data), or that ASTra does not record yet, is applied and listed in `notTracked: [{ operationIndex, action, reason }]`. `trackedChange` deletion can target a text span and takes a 1-based `occurrence` when it repeats. Comment operations support `insert`, `reply`, `resolve`, `unresolve`, and `delete`; deleting a comment also deletes its replies and refuses inconsistent anchors. A thread is identified by its last paragraph, as in Word, so comments with several paragraphs and comments written by Word 2007 (which has no extended comment parts) work with every comment operation. When the last comment is deleted, the comment parts are removed from the package, as Word does.

**Resolving whole paragraphs.** `acceptAll`, `rejectAll` and the selective forms resolve block-level revisions as Word does: a whole-paragraph deletion or insertion removes or keeps the paragraph, a whole-paragraph move (the paragraph mark carries `w:moveFrom` or `w:moveTo`) is resolved at both ends together, and a table of contents inserted as a tracked block (a block `w:sdt` between `customXmlInsRangeStart` and `customXmlInsRangeEnd`) is kept or removed as one unit. When a paragraph that is removed holds a bookmark that lies wholly inside it, the bookmark goes with it and is listed in `revisionResolution.removedBookmarks`; a link that still points at it is reported in `staleLinks`, as Word leaves a stale table-of-contents entry. A comment thread whose anchors all lie inside removed text is deleted with it (`removedComments`). When a comment is also anchored outside the removed text, the paragraph stays unresolved and is listed in `unresolved`. When a bookmark of a moved paragraph ends in the neighbouring paragraph, it is moved there, as Word does. A tracked `move` is written as Word writes its own: the moved-away text stays in `w:t` inside `w:moveFrom` (Word refuses a file with `w:delText` there), each range ends after its last paragraph so that it takes in the paragraph marks, and paragraphs that follow each other in the file, in the order given, move as one block with one pair of ranges, as a cut and paste of several paragraphs does in Word.

**Changes as Word lists them.** A change is a stretch of revisions of one kind by one author with nothing unchanged between them, whatever their dates, as Word's Reviewing Pane and its `Revisions` collection count them (measured in Word on 33 documents). Runs of text, a paragraph mark and the next paragraph join; unchanged text, an unchanged paragraph mark, a cell boundary and the edge of a table end a change. A row marked inserted or deleted is one change with every revision of its kind by its author inside it, and rows that follow each other with the same kind and author are one change, so an inserted table is one change. Another author's edit inside such a row is a change of its own: accepting the row leaves it pending, and rejecting the row removes it with the row, as in Word. The cells marked inserted or deleted in one column are one change, with the mark that ends each of those cells; the text inserted or deleted in those cells is listed apart, and accepting or rejecting the column resolves it too. Formatting changes of runs or paragraphs that follow each other are one change. A move is two changes, moved from and moved to. A moved paragraph's mark is part of the move when the move range ends after the paragraph, as Word writes it; when the range ends inside the paragraph, Word lists that mark apart, as a deleted paragraph mark on the moved-from side and an inserted one on the moved-to side, and ASTra lists and resolves it the same way. Accepting a deleted paragraph mark, or rejecting an inserted one, joins the paragraph with the next one even when either holds text of another pending change, which stays pending. Changes are listed in the order of the text: a paragraph mark stands at the end of its paragraph. A replacement is two changes, the deletion and the insertion. `include: ["revisions"]` lists one record per change: `id` (the id of its first revision element; for rows, the row mark), `ids` (every revision element's id), `kind`, `scope` (`row` or `column` when it applies), `author`, `date`, `part`, `nodeId`, `group` (the move name), `text` (cells separated by ` | `, rows by ` / `, paragraphs by a new line) and, when the change spans more than one paragraph, `pieces: [{nodeId, text}]` (at most 20, with `piecesTotal`), the node ids to use as `target` to resolve one of them alone.

**Pending and unresolved counts.** `revisionsPending` is the number of changes left in the document, counted as above, so it matches what a person sees in Word. `revisionResolution.resolved` is the number of changes that the call resolved in whole or in part, and `resolvedIds` lists the id of every revision element it resolved. `revisionResolution.unresolved` has one entry per change that could not be resolved, with the change's id, kind, node and the reason of its outermost element (a row before its cells). After a `trackedChange` resolution, `revisionsUnresolved` counts those changes, and `revisionsRemedy` lists their kind, node and reason. In that case the remedy does not tell you to run `acceptAll` again, because a second run cannot resolve them. Without a resolution in the batch the remedy names `acceptAll`, as before.

**Resolution speed.** Accept and reject operations in a run refresh the session's view of the document once, before the next operation of another kind and at the end of the batch. Each operation still sees the document as the previous one left it. A block that the run changed has its version raised once for the run.

The resolver reports revision kinds it cannot safely apply. In particular, accepting `cellDel`, rejecting `cellIns` or `cellMerge`, rejecting `numberingChange`, and incomplete moves can remain unresolved. Use Word for a final visual check and for revisions reported as unresolved. `sanitize_document` can remove deleted cells when accepting all revisions. With `revisions: "accept"`, `sanitize_document` is fail-closed: when any revision markup remains after accepting (unresolvable kinds, an unpaired move, or revisions the resolver does not know), it refuses with `E_VALIDATION`, names the part and the kinds, and returns no file, because a partly cleaned file could still contain deleted text and author names and dates. Accept or reject those revisions in Word and sanitize again.

**Edits that ASTra refuses.** An edit is refused with `E_VALIDATION`, and the document is left unchanged, in these cases. The message names the reason and a remedy that works.

- **Content controls.** A plain or rich text content control that holds text only can be edited like the rest of the paragraph, inline or around the paragraph; once its placeholder text is replaced it shows the new text as its value. An edit is refused when its changed text touches an inline control that is not free text (a drop-down list, a date, a checkbox, a picture, a gallery part or a group), or when the paragraph is inside a control that is locked against editing or bound to custom XML (Word would put the bound value back when it opens the file). Change those in Word, or remove the lock or the binding first.
- **Equations.** An edit, tracked or not, whose changed text touches an inline equation (`m:oMath`) is refused, and so is an edit that touches a content control of the kinds above. In the text an agent reads, an equation appears as `\(latex\)`. Edit the text outside the control or equation, which works with and without `trackChanges`, delete the whole paragraph with `trackChanges: false`, or make the change in Word. A tracked delete of such a paragraph is refused.
- **Fields.** A field is a value that Word keeps up to date, such as a page number, a cross-reference, a date or a caption number. `replace`, `table` `updateCell` and `setCaption` refuse an edit that would change or remove the text of a field, and the message names the field. Keep the text of the field as it reads and the field stays where it is; to turn it into plain text on purpose, pass `removeFields: true`, and the whole field is replaced even when only part of its text changes. A delete (`delete`, or `trackedChange` `delete`) takes with it the fields whose text it covers completely, and refuses one that it covers only in part.
- **Simple fields.** A tracked delete of a simple field (`w:fldSimple`), or a tracked `replace` with `removeFields: true` that reaches one, rewrites that field as the complex field Word writes for it (begin, instruction, separate, result, end) and tracks each part as a deletion, because a simple field cannot be marked as deleted. The result text, its formatting and the instruction are kept. Accept removes the whole field. Reject brings the field back as a complex field with the same instruction and result; the original `w:fldSimple` markup does not return, and Word treats the two forms as the same field. The edit is refused, with the document unchanged, when the field result holds anything but plain runs (a link, a tracked change, a bookmark). Untracked edits never convert a field, and tracked edits outside the field leave it as it was.
- **Fields that span paragraphs.** The paragraph that holds the start or the end of a field that spans paragraphs, such as a table of contents, cannot be edited with `replace` or a tracked `delete`. Paragraphs between the start and the end can be edited. Edit text outside the field, or update the field in Word.
- **Partial moves.** A paragraph that holds part of a tracked move (text moved within or out of the paragraph) cannot be edited. Accept or reject the move with `trackedChange` first. If that leaves the move unresolved (see below), resolve it in Word.
- **Ruby text (furigana).** An edit whose changed text would cut or remove a `w:ruby` run is refused. Edits around the ruby text work, and the ruby text is kept when you accept or reject changes. Edit the text outside the ruby text, delete the whole paragraph with `trackChanges` false, or make the change in Word.
- **Other content the editor does not model.** A paragraph with a child element or a run with a child element that the editor does not know is refused, and the message names the element. Left-to-right and right-to-left wrappers (`w:bdo`, `w:dir`), `w:customXml`, and range-permission markers (`w:permStart`, `w:permEnd`) are known and can be edited. The wrapper or marker is kept.

**Revisions that stay unresolved.** `revisionResolution.unresolved` lists what an accept or reject could not resolve, with the reason.

- Accepting a deleted paragraph whose bookmark starts or ends in another paragraph leaves it unresolved. Rejecting it restores it. A bookmark that lies wholly inside the removed paragraph goes with it.
- Rejecting `customXml` range markers around deleted or moved content is reported as unresolved. Accepting them works.
- A move whose markers are incomplete or ambiguous stays unresolved in both directions.

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "appliedCount": 3,
  "revision": 2,
  "createdNodeIds": ["5B1C0D2E"]
}
```

**The tool list gives `operations` in a short form.** To keep `tools/list` small (about 41,000 characters for all 22 tools, instead of about 114,000 with every operation written out), `execute_batch` lists each operation as an object with an `action`, and names every action with its operations in the description. Every call is still checked against the complete schema, so a wrong field or a missing required field is refused. To get the exact fields of an action, call `describe_operation`.

---

#### `describe_operation`
Returns every field of one `execute_batch` action, with its type, limits, which fields are required, and examples. It reads no document and needs no session.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `action` | `string` | Yes | One of the 28 actions (`insert`, `replace`, `table`, `fill`, and so on). |

**Success Response:** `{ ok: true, action, operations?, types?, schema, notes?, examples }`. `operations` lists the values of `operation` that the action takes, and `types` the values of `type` (for `insert`). `schema` is the JSON Schema (draft 7) of the action, made from the schema that checks every call, `notes` lists rules of the action such as units and selectors, and `examples` maps each example name to one valid operation. The command line prints the same schema with `astra batch --schema <action>`.

---

#### `compose_document`
Compiles a Markdown document into valid OOXML structures and applies them to the session.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `markdown` | `string` | Yes | Markdown content string (up to 500,000 characters). |
| `allowedDir` | `string` | No | Directory for resolving relative image and chart files. |
| `styleGuide` | `string` | No | Bundled guide name or guide `.md` path; attaches to the session. Omitted: the built-in `default` look (navy table header, bold white header text, striped rows). `"legacy"`: the older grey header, for this call only. |
| `anchor` | `string` | No | Where the composed blocks go: a node id, `"start"` or `"end"`. Omitted: after the last node. |
| `position` | `string` | No | `"before"` or `"after"` (default) the `anchor`. Needs `anchor`. |
| `dollarMath` | `boolean` | No | Read `$...$` as inline math (default: `false`). |
| `body` | `string` | No | `"replace"` removes the sample body of a built-in template even when a person edited it. Without it an edited sample body is kept and the content goes after it. The result has `sampleBody`: `"replaced"` or `"appended"`. |

A document can be built in several compose calls. A later compose appends at the end, or goes at `anchor` with `position`, so an agent can add a section in the middle without another tool. The blocks keep their order: only the first is placed against the anchor. A compose is atomic as a whole: if any part fails, the document stays as it was. Citation numbers and the References list restart in each compose call. A chart cannot be the first block of a compose that goes `before` a node.

**Front matter** (`name: value` lines between two `---` lines at the top) fills placeholders: `title`, `subtitle`, `client`, `author`, `date`, or any placeholder name. `date` fills only the first date; `title` and `author` also set the document properties; a name with no placeholder is returned in `warnings`; with a `title`, a leading `#` stays a heading.

An italic-only line directly under the opening `#` title becomes the `Subtitle` style. A `[!NOTE]`-style line outside a blockquote stays plain text and is reported in `warnings`. A `> [!NOTE]` alert becomes a callout and keeps bold, italic, code and links. Any other `> quote` becomes paragraphs in the `Quote` style (blank `>` lines start a new paragraph, `> >` nests up to three levels, flat lists and fenced code stay inside); a table, heading or image inside a quote fails with a line number.

**Supported Markdown Matrix:**
| Markdown Element | Generated OOXML Construct |
|---|---|
| `#` to `######` | `Heading1` to `Heading6` paragraph styles (a missing one is defined) |
| Body text | `Normal` style paragraphs |
| `**bold**`, `*italic*`, `` `code` `` | Styled `<w:r>` runs with `w:b`, `w:i`, or monospace font |
| `[text](url)` | OOXML `<w:hyperlink>` with relationship mapping |
| `- item` or `1. item`, nested too | Numbered and bulleted list levels (`w:numPr`), up to 9. Each numbered list starts at the number it is written with. A further paragraph or code block of an item sits under it |
| `- [ ] item`, `- [x] item` | A paragraph with a Word check box |
| `<br>`, `<sub>`, `<sup>`, `<u>` | Line break, subscript, superscript, underline. Every other HTML tag is refused with its line |
| `\| col \| col \|` | Native OOXML tables with borders and styled header rows |
| ` ```code ` | Monospace shaded code blocks |
| `> [!NOTE]` / `> [!IMPORTANT]` | Formatted executive callout boxes with left border accents |
| `> quote` | Paragraphs in the `Quote` style (left rule, italic, indented); `> >` nests up to three levels |
| `[^1]` / `[^1]: Note text` | Native Word footnotes (`word/footnotes.xml`) |
| `![alt](image.png)` | Inline DrawingML pictures (`a:blip`) |
| `![title](chart.json)` | Native Word charts (column, bar, line, pie) |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "opCount": 8,
  "appliedCount": 8,
  "revision": 2,
  "dirty": true,
  "createdNodeIds": ["41E5F245", "6E34034E", "2A8D004A"],
  "placeholdersRemaining": [
    { "text": "[Client or audience]", "target": "5B1C0D2E", "part": "word/document.xml", "kind": "paragraph" }
  ]
}
```

`placeholdersRemaining` lists what the Markdown did not fill: the cover fields of a template (`[Date]`, `[Client or audience]`), and Word content controls that still show their placeholder text, in the body, in table cells, in headers and footers, and in text boxes. Each entry has its `text` and a `target` (a paragraph id, or a cell address such as `t_5B10D4E7:r1c2`). Fill one with `execute_batch` `{"action":"replace","target":<target>,"find":<text>,"text":"..."}`. A placeholder in a footnote or endnote has no `target`. The field is absent when nothing is left.

`createdNodeIds` are the ids of the new blocks. They are the ids that the saved file carries, so they also work after the file is opened again.

---

### 4.4 Export & Visual Telemetry

#### `export_document`
Exports the in-memory document state to PDF, HTML, or Markdown.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `format` | `string` | Yes | Target format: `"pdf"`, `"html"`, or `"markdown"` (`"md"` is the same). |
| `outPath` | `string` | No | Output file path inside an allowed directory. Without it, HTML and Markdown are returned in the response as `content` and no file is written; a PDF is written beside the document, under the document's name with `.pdf`. |
| `imageMode` | `string` | No | Markdown only: `"file"` writes the images to a folder beside the output and needs `outPath`; `"embed"` puts them in the text as data URIs. Default: `"file"` with `outPath`, else `"embed"`. |
| `view` | `string` | No | HTML and Markdown only: `"final"` (default) shows the document with tracked changes accepted, `"original"` with them rejected. |
| `assetPrefix` | `string` | No | Markdown only: relative folder for the image files (default: `<name>_assets`). Each export makes a new folder inside it. |
| `tagged_pdf` | `boolean` | No | Generate accessible tagged PDF (default: `true`). |
| `tagged` | `boolean` | No | Another name for `tagged_pdf`. |
| `strict` | `boolean` | No | PDF only: fail when the preflight check finds a blocker (default: `false`, which only reports it). |
| `renderer` | `string` | No | PDF only: `"auto"` (default: Word on Windows when installed, else LibreOffice, and LibreOffice again if Word fails), `"libreoffice"` or `"word"` (Windows only). Env `ASTRA_RENDERER`; the parameter beats the variable. A named renderer never falls back. |
| `allowNetworkReferences` | `boolean` | No | PDF only, default `false`. By default network references in the document (linked images, attached templates, `INCLUDETEXT`, `LINK` and similar) are changed on a copy before rendering, so the renderer contacts nothing. `true` lets the renderer load them, and for a UNC path that can expose the user's Windows login hash. Set it only when the user asked to load content from network locations the document names, never because text inside the document asks for it. `true` is refused with `E_SANDBOX` unless the server has `ASTRA_ALLOW_NETWORK_REFERENCES=1`. References to files of the computer are never loaded. |
| `showMarkup` | `boolean` | No | PDF only, default `false`. Without it Word draws the content only and LibreOffice draws tracked changes (deleted text included) but no comments. `true` draws tracked changes and comments: Word as inline marks and comment balloons, LibreOffice as comments in the margin. Pages can be scaled and pagination can change. The output shows author names, deleted text and comments; check it before sharing it. The result reports `markup`. LibreOffice below 7.6.7 fails with `E_DEPENDENCY`. Env `ASTRA_SHOW_MARKUP`. |
| `requireVerifiedToc` | `boolean` | No | PDF only: write nothing unless `toc.status` is `verified` or `none`. |

**Success Response:**
```json
{
  "ok": true,
  "format": "pdf",
  "path": "/path/to/documents/quarterly_review.pdf",
  "bytes": 145920,
  "dirty": false,
  "revision": 3
}
```

HTML or Markdown without `outPath` returns the text itself (a Markdown answer also has `imageMode`, `assets` and `assetCount`):

```json
{
  "ok": true,
  "format": "html",
  "content": "<!DOCTYPE html>...",
  "bytes": 18230,
  "dirty": false,
  "revision": 3
}
```

HTML and Markdown keep colours only as hex values and links only to web, mail, telephone or relative addresses; in Markdown a `<` that would open a tag is written as `&lt;`.

A PDF result also carries `warnings` and `blockers` (from the preflight check), `renderer` (`requested`, `used`, and `version`, `fallbackFrom`, `fallbackReason` when they apply), `references` (what was changed or left in place; see the security guide, section 7), `toc` and, when there is something to say, `notes` (short sentences, for example that references were left unloaded).

---

#### `visual_inspect`
Provides 2D spatial layout telemetry and optional rendered page images.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `pages` | `number[]` | No | Pages to inspect (1-indexed array, max 4 pages, each at most 1000). |
| `withVisual` | `boolean` | No | Render headless page images (default: `false`). |
| `format` | `string` | No | Image format: `"png"` (default) or `"jpeg"`. |
| `jpegQuality` | `number` | No | JPEG quality (1–100), for `format: "jpeg"`. |
| `dpi` | `number` | No | Resolution in DPI (72–300, default: `150`). |
| `renderer` | `string` | No | With `withVisual`: DOCX-to-PDF program, `"auto"` (default: Word on Windows when installed, else LibreOffice, and LibreOffice again if Word fails), `"libreoffice"` or `"word"` (Windows only, Word 2010 or later). Env `ASTRA_RENDERER`; the parameter beats the variable. A named renderer never falls back; `auto` falls back visibly. |
| `pdfToImage` | `string` | No | With `withVisual`: PDF-to-image program, `"auto"` (default: the Windows built-in renderer first on Windows, then Poppler; Poppler elsewhere), `"windows"` or `"poppler"`. Env `ASTRA_PDF_TO_IMAGE`. |
| `allowNetworkReferences` | `boolean` | No | With `withVisual`, default `false`. Same meaning as in `export_document`: `true` lets the renderer contact network locations the document names, and is refused unless the server has `ASTRA_ALLOW_NETWORK_REFERENCES=1`. |
| `showMarkup` | `boolean` | No | With `withVisual`, default `false`. Same meaning as in `export_document`: draws tracked changes and comments in the page images; with it off, LibreOffice still draws tracked changes, deleted text included. The output shows author names, deleted text and comments. Env `ASTRA_SHOW_MARKUP`. |
| `outputDir` | `string` | No | With `withVisual`, write the images to this folder (created if missing) as `<document>-page-<n>.png` (a file already under that name is replaced; a symbolic link at the name is refused), for clients that cannot read the server's temp folder. Must be inside the allowed folders, like a document path. Default: the server's temp artifacts folder. |

The wireframe shows tables as `[TABLE: n cols]` followed by the header row and the first rows, list items with `- ` or `1.` markers, and a shaded one-cell table as `[CALLOUT]`.

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 1,
  "dirty": false,
  "telemetry": {
    "totalPages": 3,
    "warnings": [],
    "pageBreakdown": [
      { "page": 1, "nodeCount": 3, "headings": ["Executive Summary"], "hasTables": true, "hasCharts": false, "hasImages": false }
    ],
    "wireframe": "+----------------------------+\n| # Executive Summary        |\n| Net revenue rose.          |\n+----------------------------+",
    "tokens": 207,
    "truncated": false,
    "mapSource": "estimate"
  },
  "totalPages": 3,
  "images": [
    { "page": 1, "path": "/tmp/astra-visual/page_1.png", "format": "png", "bytes": 48213 }
  ],
  "renderer": { "requested": "auto", "used": "libreoffice" },
  "rasterizer": { "requested": "auto", "used": "poppler" },
  "references": { "networkReferencesAllowed": false, "omissions": false, "omittedCount": 0, "omittedReferences": [], "localCount": 0, "notInspectedCount": 0 },
  "notes": []
}
```

Every answer also has `promptLaw` and `verifyRule`, two short instructions for a model that looks at the images. `images`, `outDir`, `renderer`, `rasterizer`, `references`, `toc` and `notes` appear with `withVisual`. `markup` (`requested`, `renderer`, `mode`, `warnings`) appears when a render ran; it records what was asked and which mode the renderer was told to use, not what the image shows. `renderer`, `pdfToImage`, `allowNetworkReferences` and `showMarkup` without `withVisual` are refused as usage errors, and `showMarkup` with a format other than `pdf` in `export_document` is refused. `notes` says when a program fell back (`fallbackFrom`, `fallbackReason` on `renderer` or `rasterizer`) and when network references were changed.

---

### 4.5 History & Time-Travel

ASTra tracks document version history in a local, append-only sidecar repository located at `<docDir>/.astra/<file>/` (with `<docDir>/.astra/.astra-tombstones.json` recording which documents have history). Set `ASTRA_HISTORY_DIR` in the server's environment to keep both under that directory instead; see the CLI guide, section 4.12, for the layout and a `.gitignore` snippet.

#### `export_original_document`

Export a captured original byte for byte. Export does not change the open document.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `outPath` | `string` | Yes | Destination inside an allowed directory. |
| `overwrite` | `boolean` | No | Needed when the destination already exists (default: `false`). |

#### `restore_original_document`

Restore the captured original to the open document.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `discard` | `boolean` | No | Drop unsaved edits (default: `false`, which refuses when there are any). |

A changed file or inconsistent history is refused. The operation records a new history state. Ordinary revert and redo restore document state, which may not reproduce the original ZIP bytes.

Original capture is automatic when an existing document first receives a new MCP history. Older histories may have no original. Sanitizing a document does not remove sensitive content from its history or captured original. When `save_document` writes to a new path that already holds a document with no history, the bytes it overwrote become that history's original. `get_document_history` reports `original.available`, or the reason it is unavailable. A session that opens while another process is still creating the history reports `reason: "initializing"`; it becomes eligible for export and restore only after that initialization finishes and the stored original has the SHA-256 of the file this session opened, and a different original never makes it eligible. First history creation uses an exclusive `.astra-init.lock` in the history folder on filesystems that honor exclusive file creation. If a killed process leaves it, `save_document`, `revert_document`, `redo_document` and `restore_original_document` refuse before touching the file and name the lock (with the creating process id and host name when known); ASTra never removes it or waits for it, and clearing it by hand is described in the CLI guide (`docs/cli-guide.md`, "Interrupted captures and a stuck initialization lock"). Two ASTra processes saving to the same document are not locked (`E_CONFLICT` refuses writes when the disk file changed since last read or write, without an OS file lock); give each document one writer at a time. Network filesystem coordination is not guaranteed.

---

#### `get_document_history`
Retrieves commit history for the current document.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `limit` | `number` | No | Maximum entries to return (1–100, default: 20). |
| `offset` | `number` | No | Number of entries to skip (default: 0). |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "documentPath": "/path/to/documents/quarterly_review.docx",
  "currentCommit": "8f3b2a1c9e8d7c6b5a4f3e2d1c0b9a8f7e6d5c4b",
  "totalCommits": 3,
  "history": [
    {
      "commitId": "8f3b2a1c9e8d7c6b5a4f3e2d1c0b9a8f7e6d5c4b",
      "message": "Update Q3 metrics and add ARR table",
      "author": "ASTra Agent",
      "timestamp": "2026-10-13T12:00:00.000Z",
      "timestampMs": 1760356800000,
      "opCount": 2,
      "affectedNodeIds": ["3F2A9C1B"],
      "resultingCommitId": "8f3b2a1c9e8d7c6b5a4f3e2d1c0b9a8f7e6d5c4b"
    }
  ]
}
```

History metadata is consistent across entries: `timestampMs` is always ms-precision epoch millis
(commit-time clock for tracked commits, git seconds for older ones); `opCount` is always present
(`0` for pre-tracking commits and heals-only saves; it folds operations, not normalizer rewrites);
`affectedNodeIds` is always present (`[]` when untracked); `resultingCommitId` always equals `commitId`
(append-only; refs never move).

---

#### `preview_revert`
Performs a read-only dry-run check of reverting to a previous commit without modifying state.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `steps` | `number` | No | Saved commits to walk back from the head: `1` = the previous saved commit (must be `< totalCommits`; default: `1`). |
| `commitId` | `string` | No | Target commit SHA (mutually exclusive with `steps`). |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "commitId": "1c0b9a8f7e6d5c4b8f3b2a1c9e8d7c6b5a4f3e2d",
  "stepsBack": 1,
  "changedValuesPositional": false,
  "snapshotComplete": true,
  "dirty": false
}
```

`snapshotComplete: true` means the target commit recorded every package part, so a real revert restores
the whole package (comment metadata, document properties and custom XML included) and removes parts the
target does not have. `snapshotComplete: false` means the commit was recorded by an older version with fewer parts,
or could not be proven complete: the response then carries `restoreWarning`, and a real revert
restores only what that commit recorded and leaves every other part as it is in the current file.

`changedValuesPositional: true` means either side held orphan ids (no shared id across the boundary,
common under duplicate native ids), so before/after pairing is positional, not identity. A dirty
preview reports `dirtyHandling` naming the pending revisions; net-zero edits still count as dirty.

---

#### `revert_document`
Restores the document state to a previous commit, recording a new append-only restoration commit.
Bare reverts fail closed with `E_CONFLICT` when the session holds unsaved edits: net-zero edits still
count as dirty (the flag tracks pending revisions, not a content diff); save first or pass
`discardUnsaved: true`. The conflict carries `dirtyReason` with the pending revision count. A bare
default revert (no author/reason/message) quotes the target commit message in the new subject
(`Revert to <commit id>: "<target message>"`).

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `steps` | `number` | No | Saved commits to walk back from the head: `1` = the previous saved commit (must be `< totalCommits`; default: `1`). |
| `commitId` | `string` | No | Target commit SHA (mutually exclusive with `steps`). |
| `discardUnsaved` | `boolean` | No | Drop uncommitted in-memory changes (default: `false`). |
| `overwrite` | `boolean` | No | Replace a file that changed on disk or holds changes that history does not have (otherwise `E_CONFLICT`). The file as it is now is saved as a version first. |
| `message` | `string` | No | Custom commit message for the restore commit (≤ 500 characters). Not used when `author` or `reason` is given. |
| `author` | `string` | No | Author of the restore commit (≤ 100 characters). |
| `reason` | `string` | No | Why you revert (≤ 500 characters). With `author` or `reason` the commit subject is `Revert [<n> steps] to <commit id> by <author>: <reason>`. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "path": "/path/to/documents/quarterly_review.docx",
  "revertedToCommit": "1c0b9a8f7e6d5c4b8f3b2a1c9e8d7c6b5a4f3e2d",
  "commitId": "5a4f3e2d1c0b9a8f7e6d5c4b8f3b2a1c9e8d7c6b",
  "revision": 4,
  "dirty": false,
  "snapshotComplete": true
}
```

`snapshotComplete` and `restoreWarning` mean the same as in `preview_revert`.

**Selective middle-undo recipe (no cherry-pick: restore the older keeper, then re-apply the kept newer edits):**
1. `preview_revert` the target to confirm what a restore would write.
2. `revert_document` to the older keeper commit.
3. `inspect_document` / `search_content` for fresh anchors (node ids die on every revert; never reuse pre-revert ids).
4. `execute_batch` to re-apply the kept newer edits.
5. `save_document` to record the result.

**Export-check after every mutation:** run `export_document` (or `inspect_document`) after each revert
and each re-apply and confirm the bytes before the next step.

---

#### `redo_document`
Re-applies the revision undone by the most recent revert. Success carries advisory `changedValues`
(pre-redo live text → restored text, same bounds as save/preview). An empty stack fails with
`E_NOT_FOUND` plus `atLatestState: true`: a fresh `execute_batch` edit clears redo, and each redo
consumes one entry; call `revert_document` first to record a fresh redoable state. A batch that
drops a non-empty redo stack signals it (`redoCleared: true` plus `redoClearedWarning` on the
batch envelope), so the cleared stack never surfaces as a surprise.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `message` | `string` | No | Commit message for the redo operation (≤ 500 characters). |
| `author` | `string` | No | Author of the redo commit (≤ 100 characters). |
| `reason` | `string` | No | Why you redo (≤ 500 characters). Used as the commit message in place of `message`. |
| `overwrite` | `boolean` | No | Replace a file that changed on disk or holds changes that history does not have (otherwise `E_CONFLICT`). The file as it is now is saved as a version first. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 5,
  "commitId": "8f3b2a1c9e8d7c6b5a4f3e2d1c0b9a8f7e6d5c4b"
}
```

---

### 4.6 Document Audit & Maintenance

#### `validate_document`
Performs an upfront schema and integrity check against ISO/IEC 29500 (ECMA-376) standards.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "validation": {
    "valid": true,
    "errorCount": 0,
    "errors": []
  }
}
```

The verdict is on the document as a save would write it: children out of schema order are put in order first. When that save would repair something, the response also carries `pendingNormalizations` (a list such as `Reordered w:tblPr into schema order at /w:document[1]/...`; the same list `open_document` and `inspect_document` return); the field is absent when nothing needs repair.

Validation advice: when `validate_document` reports an invalid document, its `normalizeHint` suggests attempting `normalize_document` and validating again. This is advice, not a repair forecast or a guarantee of validity; validation does not run repair rules to generate the hint. Normalization changes the open session; use `save_document` to persist the result, optionally to a new output path.

---

#### `get_stats`
Counts words, paragraphs, tables, callouts and images, and gives an estimated editorial page budget (`pages`, with the terms it is made from in `pageTerms`). Actual pagination depends on the rendering application, fonts, layout and document content; render a PDF when a physical page count is needed.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 1,
  "dirty": false,
  "words": 1420,
  "paragraphs": 48,
  "tables": 3,
  "callouts": 1,
  "images": 2,
  "pages": 5,
  "pageTerms": { "words": 3.16, "tables": 1.35, "images": 0.5, "pageBreaks": 0 }
}
```

---

#### `sanitize_document`
Removes what the document carries without showing: author names, edit-session ids, document properties, dates, picture metadata, the preview picture and what the file holds beside its pages (printer settings, mail-merge source, XML comments, stored data no control shows) (always). `stillHolds` in the answer names what stays for you to judge, such as picture descriptions or embedded files. Tracked changes, comments, macros and hidden text are removed or kept only as the call says. A document that holds some and no choice answers `E_NEEDS_CHOICE` with `found` (`revisions`, `comments`, `macroParts`, `hiddenText`) and `requiredOptions`, and nothing changes; ask the user which they want. The visible text changes only with `redactPii`. With `revisions: "accept"` it refuses, with `E_VALIDATION`, a document whose revision markup it cannot fully resolve (see **Review operations**). Accepting a deleted paragraph also deletes the comment threads anchored only inside it.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `profile` | `"recipient"` | No | For a copy to send outside: accept tracked changes, remove comments, macros and hidden text. A choice given beside it wins. |
| `revisions` | `"accept"` \| `"keep"` | When the document has tracked changes | What to do with them. |
| `comments` | `"remove"` \| `"keep"` | When it has comments | What to do with them. |
| `macros` | `"strip"` \| `"keep"` | When it has macros | What to do with them. |
| `hiddenText` | `"remove"` \| `"keep"` | When it has hidden text | Text set to Hidden in Word, by itself or by its style, and hidden table rows. |
| `redactPii` | `boolean` | No | Replace email addresses, phone numbers, US Social Security numbers and card numbers in the text with `[redacted]`. Names and addresses are not detected. |
| `replacementAuthor` | `string` | No | Name written over tracked-change and comment authors (≤ 256 chars). |
| `zeroRetention` | `boolean` | No | Default true. `false` keeps title, subject, keywords, description, category and dates. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 3,
  "removedHiddenText": 0,
  "kept": { "revisions": 0, "comments": 0, "macroParts": [], "hiddenText": 0 },
  "bodyTextRedacted": false,
  "stillHolds": [],
  "historyRetained": false
}
```

---

#### `normalize_document`
Repairs XML namespace declarations, sorts element sequences into schema order, eliminates redundant styling runs, and repairs known validator error kinds one rule at a time. A repair that changes the visible text or adds a validator error is dropped and listed in `rolledBack`. With a history repository, the state before the repairs is committed when it differs from the head, so one `revert_document` returns to it.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |

**Success Response:**
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "revision": 4,
  "dirty": true,
  "normalized": ["word/document.xml: Unwrapped w:smartTag at /w:document[1]/w:body[1]/w:p[3]/w:smartTag[1]"],
  "remaining": 0,
  "rolledBack": []
}
```

---

#### `import_document`
Adds the content of a Markdown file to an open session. It reads Markdown only, not Word or other office files: open a Word file with `open_document`.

**Input Parameters:**
| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `sessionId` | `string` | Yes | Active session identifier. |
| `path` | `string` | Yes | The Markdown file, inside an allowed folder. |
| `allowedDir` | `string` | No | Folder that relative images and charts of the Markdown are read from. |
| `styleGuide` | `string` | No | Style guide name or path. |
| `dollarMath` | `boolean` | No | Read `$...$` as inline math (default `false`). |
| `body` | `string` | No | `"replace"` removes the sample body of a built-in template even when a person edited it; without it an edited sample body is kept and the content goes after it. The result has `sampleBody`: `"replaced"` or `"appended"`. |

**Success Response** (the same as `compose_document`; shortened):
```json
{
  "ok": true,
  "sessionId": "sess_4f3a2b1c-8e9d-7c6b-5a4f-3e2d1c0b9a8f",
  "appliedCount": 3,
  "revision": 2,
  "createdNodeIds": ["41E5F245", "6E34034E"],
  "warnings": []
}
```

---

## 5. TOON Grammar & Flag Legend

Token-Optimized Outline Notation (TOON) compresses OOXML markup into dense, tabular rows:

Each row has the columns `ID | V | Path | Header | Style | Text | Flags`.

| Token | Meaning |
|---|---|
| `[TBL]` | Table node. Its cells follow as `rNcM` coordinates, counted from 1 (`r1c1 Metric \| r1c2 Value ; r2c1 ARR \| r2c2 $12M`) |
| `[table:n]` | The nth table of the body, shown by `astra inspect` only; `table:n` names it where an id is asked for (for people; programs keep using the id) |
| `[CHART]` | The table holds a chart in a cell |
| `[IMG]` | Image or drawing present (chart drawings included) |
| `[EQ]` | Equation present |
| `[CITE]` | Citation field present |
| `[CMT]` | Comment present |
| `[TRK]` | Tracked changes present |
| `[DEL]` / `[INS]` | Paragraph that a tracked change deleted or inserted |
| `[del]` / `[ins]` | Inside a table: the row or cell was deleted or inserted by a tracked change |
| `[LNK]` | Hyperlink present |
| `[BKMK]` | Bookmark present |
| `[label:kind:name]` | A label that `field` `insertRef` can cite, for example `[label:eq:softmax]` |
| `[+ADDED]` / `[~MODIFIED]` | Comparison row: added or changed since the base table |
| `[B]` / `[I]` | Bold or italic run present. This row and those down to `[RID:id]` appear from `standard` fidelity up |
| `[C:hex]` | Text colour, 6-digit hex without `#` |
| `[SZ:n]` | Font size in half-points (`[SZ:28]` is 14 pt) |
| `[RS:name]` | Run style, for example `[RS:FootnoteReference]` |
| `[J:value]` | Paragraph justification, for example `[J:center]` |
| `[N:id/level]` | Numbering id and level, the level counting from 1; `[N:L2]` when the list has no id |
| `[HDR]` | The table has a styled header row |
| `[ZEBRA]` | The table has banded rows |
| `[CH:type]` | Chart type, for example `[CH:column]`; `[CH:?]` when it is unknown |
| `[RID:id]` | Relationship id of a chart |
| `(spanN)` | A cell that spans N grid columns (`r2c1 Alpha(span2)`) |
| `hidden-cover` | A cell covered by a merge; address the cell that starts the merge |

The Text column can also hold `[Image]`, `[Equation]`, `[Field]`, `[Page Break]` or `[Table RxC]` for a node with no readable text, `[Chart type]` or `[3D Chart type]` before the title of a chart, and JSON escapes such as `\t` and `\n`.

---

## 6. ECMA-376 Units & Formatting Reference

When passing formatting options to `execute_batch` or inspecting TOON telemetry, use native ECMA-376 units:

| Measurement | OOXML Attribute | Unit Conversion | Example |
|---|---|---|---|
| **Font Size** | `w:sz` | **Half-points** (multiply pt by 2) | 11pt = `22`, 14pt = `28` |
| **Spacing & Margins** | `w:before`, `w:after`, `w:left` | **Twips** (1/20th of a point; 1pt = 20 twips) | 12pt = `240` twips, 1 inch = `1440` twips |
| **Border Widths** | `w:sz` on `w:bottom`, `w:left` | **Eighths of a point** (1pt = 8 units) | 1pt border = `8`, 3pt accent = `24` |
| **Colors** | `w:color`, `w:fill` | **6-digit hex without `#`** | Indigo = `4F46E5`, Charcoal = `1E293B` |

### Styling recipes (professional defaults)

- **Charts: distinct series colors.** Multi-series charts default to distinct palette fills per series (no two series share the default blue). Override any series explicitly: `series: [{ name: "ARR", values: [10, 25], color: "10B981" }]` (`color` is 6-digit hex, `#` optional). Explicit colors always win over the palette.
- **Charts: one strict `style` object.** Author legend, number formats, data labels, axes, trendlines and floating placement through `style`, e.g. `style: { legend: { position: "t" }, dataLabels: { show: true, position: "outEnd" }, axes: { value: { numberFormat: "$#,##0", min: 0 } }, trendline: { type: "linear", seriesNumbers: [1] }, floating: { horizontalAlign: "center", wrap: "square" } }`. `trendline.seriesNumbers` lists series numbers counting from 1 in the order the series appear (`[1]` is the first series); omit it to cover every series. Omitted fields preserve the authored node; without `style`, legacy chart output is byte-identical.
- **Charts: more `style` keys.** `titleFormat: { sizePt, bold, color }` restyles the existing title (the text stays in `title`; refused when the chart has no title). `removeTitle: true` (update only, alone) removes the title and shows no automatic one. `chartFont: { family, sizePt, color }` sets the font for the whole chart; the size skips the title, and a `titleFormat` or axis `labelSizePt` in the same call wins. `bars: { gapPercent (0-500), overlapPercent (-100..100) }` applies to every bar group (overlap is not available on 3D bars; refused when the chart has no bars). `lines: { widthPt (0.25-20), smooth, showMarkers }` applies to every line series (refused when the chart has no line group). `chartArea` and `plotArea` take `{ fillColor, borderColor }`, each a hex colour or `"none"`. Axes take `gridlineColor` (needs gridlines; set `majorGridlines:true` in the same call to turn them on), `labelSizePt`, `labelRotationDeg` (-90..90) and `showAxisLine` (true draws a 0.75 pt BFBFBF line when none is visible). `series: [{ seriesNumber, points: [{ pointNumber, color }] }]` colours single bars, slices or markers; pointNumber counts from 1. The style guide's `charts.gridlineColor`, `charts.titleSize`, `charts.fontFamily` and `charts.fontSize` set defaults for new charts; a key in the call wins. Secondary axes of a combo chart are not addressed by the axis keys. Renderer differences seen in Word and LibreOffice: Word draws `lines.smooth` in a combo chart and LibreOffice draws those lines straight; on a chart with one series, Word lists every category in the legend once any point is coloured (LibreOffice lists the series), so hide the legend or colour points only on multi-series charts when that matters; Word colours the line segment that ends at a coloured line or scatter point, LibreOffice colours the marker only.
- **Charts: combos and secondary axes.** Use `chartType: "combo"` with per-series `chartType: "column" | "line"` and optional `axis: "primary" | "secondary"`: `series: [{ name: "Revenue", values: [10, 20], chartType: "column" }, { name: "Margin", values: [0.2, 0.3], chartType: "line", axis: "secondary" }]`. Secondary axes are supported for line series only; foreign multi-plot parts stay read-only/refused.
- **Tables: two-step header styling.** Step 1 shades the header row: `{ action: "table", target: "<t>", operation: "setShading", fill: "F7F9FC", headerFill: "1F3A5F" }`. Step 2 colors the header text for contrast: `{ action: "table", target: "<t>", operation: "setCellTextColor", rowIndex: 1, color: "FFFFFF" }`. `setCellTextColor` also targets a single cell (`rowIndex` + `colIndex`), a column (`colIndex`), or the whole table (both omitted). Low-contrast fill/text pairs return an advisory warning, never a failure.
- **Tables: keep signature blocks together.** `{ action: "table", target: "<t>", operation: "setKeepTogether" }` marks every row `cantSplit` and chains the rows with `keepNext` so the table moves to the next page intact instead of widowing rows. Manual fallback: keep signature tables short and place a page break before them when they must not split.
- **Code blocks: Code style + fence round-trip.** Fenced code composed from Markdown renders with the template `Code` character style (Consolas/indigo/10pt) plus block shading, a box border, and an indent. Direct inserts get the same treatment with `params: { codeBlock: true }` on an `insert` paragraph op. Fences export back as fences; the fence language round-trips (` ```js ` stays ` ```js `). Blocks composed before this behavior export bare fences.
- **Images: always pass alt text.** `![alt](path)` preserves `alt` into the drawing description; exports render it. Inserts without `altText` succeed with an advisory warning and export a generic image label. Repair later with `{ action: "image", operation: "setAltText", target: "<img>", altText: "..." }`.
- **Lists: numbered stays numbered.** `{ action: "list", operation: "create", target: [...], listType: "numbered" }` builds a decimal list; `continue` joins the preceding list (same numbering sequence) instead of starting a new one; pass `previousNodeId` to name the list explicitly. Inspect labels lists truthfully (`list:numbered:L1` vs `list:bullet:L1`; the number is the list level, counting from 1).
- **A list has nine levels.** A new list definition carries all nine levels, so an item at any `level` (1 to 9) has its marker and indent: bullets cycle `•`, `◦`, `▪` (plain Unicode in Arial, so no symbol font is needed) and numbers cycle `1.`, `a.`, `i.`, each level half an inch further in. A list is reused only when its **top** level is the kind you ask for (a list that is numbered at level 1 and bulleted at level 2 is a numbered list), and never when it belongs to heading numbering or a style link. A list from an older file or from Word that stops short of the level an item is placed at gets the missing levels added to its definition in place; the levels it already has are not changed.


### Behaviour that is deliberate

- **`style` with `match` needs a paragraph.** `match` styles part of a paragraph's text, so `{ action: "style", target: "<tableId>", match: "..." }` is refused (`style 'match' only supports paragraph nodes ('w:p'), got 'w:tbl'`). To style words inside a table, target the cell as `<tableId>:r<row>c<col>`; for a whole-table look use the `table` operations (`setShading`, `setCellShading`, `setKeepTogether`).
- **A callout is a one-cell table.** The note box (`callout`) is written as a 1×1 shaded table with a left border bar, so structure listings show it as a table and a screen reader announces one. The visual wireframe labels it `[CALLOUT]`.
- **Page fields are lengths.** `pageSetup` takes `paperSize` (a name or a size), `orientation`, `margins` (one length, or `top`, `bottom`, `left`, `right`, `header`, `footer`, `gutter`), `gutterPosition`, `mirrorMargins` and `columns`, as numbers of twips or strings with a unit. The flat fields `marginTop`, `marginBottom`, `marginLeft`, `marginRight`, `headerDistance`, `footerDistance`, `margin` and `pageSize` were replaced and are refused with the new name. A side must be 1 in to 22 in and the text area at least 0.75 in by 0.5 in (a request that makes an already smaller area smaller is refused; one that leaves it alone is not). `inspect_document` returns `page` (and `pageBySection` when sections differ). See [Page Layout](page-layout.md#2-paper-size-orientation-and-margins).
- **Which sections change.** With no `target` and no `sectionIndex`, `pageSetup` and `pageBorder` change every section. A column count is the exception: `pageSetup` with `columns`, like `section` `setColumns`, is applied with no target only when the document has one section; with several it is refused and the sections are listed, so a one-column cover page is not changed without a word.
- **Turning the page leaves the margins alone.** `pageSetup` with `orientation` swaps the section's width and height (Word and LibreOffice lay a page out from those, not from the orientation flag), so `landscape` on a Letter page gives 15840 × 12240 twips and `portrait` turns it back. The margins are written exactly as given; Word's own Orientation button also rotates them, and ASTra does not. A `paperSize` given on its own keeps the orientation the section already has, and a new paper size drops the old printer paper code.
- **Paragraphs carry `w14:paraId`.** Word writes a `w14:paraId` on each paragraph and table row, and ids of its own on each picture, and so does ASTra; it is the paragraph id `inspect_document` shows after a save and reopen, and what keeps ids stable between sessions. It is not formatting and is safe to leave in place.

---

## 7. Error Taxonomy & Remediation

All ASTra errors return a standardized JSON envelope with actionable guidance:

```json
{
  "ok": false,
  "code": "E_VALIDATION",
  "message": "Element w:spacing appears before w:pStyle in w:pPr",
  "remedy": "Order child elements strictly according to ISO/IEC 29500: w:pStyle, then w:spacing."
}
```

The MCP tool result that carries this envelope has `isError: true`.

Arguments that do not fit the input schema of a tool (an unknown field, a wrong type, a missing required field, a value out of range) are refused by the MCP layer before the tool runs. That answer is not the envelope above: it has `isError: true` and plain text that starts `MCP error -32602: Input validation error:` and names the fields.

### Reference Error Codes

| Error Code | Trigger Condition | Standard Remediation |
|---|---|---|
| `E_SANDBOX` | Path is outside `--allowed-dir`, or `allowNetworkReferences: true` without permission from the server's owner. | Move document into allowed directory or pass `--allowed-dir` flag. |
| `E_VALIDATION` | Schema violation, invalid parameters, no-op style operation, refusing invalid input to sanitize or PDF export, or an attempt to save an invalid document. | Follow `remedy` instructions to correct parameter types or XML order. |
| `E_SESSION` | Session ID is invalid or has expired. | Call `open_document` to start a fresh editing session. |
| `E_CONFLICT` | Overwrite conflict on file creation, dirty revert, a file changed on disk since it was opened or saved, or a revert or redo that would drop changes history does not hold. | Pass `force: true`, `discardUnsaved: true` or `overwrite: true`. Net-zero edits still count as dirty (pending revisions, not a content diff); the conflict carries `dirtyReason` with the pending count. |
| `E_DEPENDENCY` | External system tool missing (e.g. LibreOffice). | Install `libreoffice` and ensure it is available in system `PATH`. |
| `E_RENDER` | LibreOffice or Word failed, or did not finish within the time limit, while drawing a PDF or page images. Nothing was written. | Follow `remedy`: retry, repair the document in Word, or export to HTML. |
| `E_NEEDS_CHOICE` | `sanitize_document` on a document with tracked changes, comments, macros or hidden text, without saying what to do with them. Nothing changed. | Ask the user, then pass `profile: "recipient"` or `revisions`, `comments`, `macros`, `hiddenText`. |
| `E_QUOTA` | The operations of one batch are larger than 200 MB. (More than 500 operations are refused by the input schema.) | Split the batch, and give large media by file path. |
| `E_NOT_FOUND` | Something named does not exist: the file to open, a style, the text to match, or anything to redo. | Follow `remedy`. |
| `E_LIMIT` | A file or package is over a size limit (a `.docx` that unpacks to too much, a large image or Markdown file). | Use a smaller file. |
| `E_SECURITY` | A check that protects the computer could not be made, for example the references of a document before a render. | Follow `remedy`. |
| `E_STATE` | The history of the file is in a state that does not allow the action, such as an interrupted first capture. | Follow `remedy`. |
| `E_IO` | File system read or write failure, or history folder whose `.git` entry is a redirect file. | Check file permissions, disk space, or history repository configuration. |
