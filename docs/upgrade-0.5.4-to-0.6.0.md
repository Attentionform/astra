# Upgrade guide: 0.5.4 to 0.6.0

How to move from ASTra 0.5.4 to 0.6.0. Read every section that matches how you use ASTra.

## Before you upgrade

- **All packages move together to `0.6.0`:** `@attentionform/astra`, `@attentionform/astra-mcp-server`, `@attentionform/astra-engine`, and `@attentionform/ooxml-validator`. Update internal dependency ranges (`^0.5.4` does not admit `0.6.0`).
- **Node.js 22.19 or newer** is required for all npm packages.
- **Python is split into two wheels and is SDK-only:** `pip install attentionform-astra` installs both `attentionform-astra` and `attentionform-astra-validator` automatically (Python 3.10+). It adds no `astra` command; use the install script or npm for the CLI, MCP server, and skill. Alpine/musl Linux is not supported.
- **One writer per file:** conflict detection now refuses writes over externally modified files (`E_CONFLICT`).

## Breaking changes

### 1. Stable IDs for tables and sections

- Table IDs are now `t_` plus the first cell's paragraph ID (no longer `t_1` or `t_01`). Use `table:1` when addressing a table by number.
- Section IDs are now `sec_` plus the break paragraph's ID (`sec_root` remains for the first section).
- After a batch, changed blocks hold the saved file's state with a new `version`.

**Action:** replace hard-coded `t_1` / `sec_2` references with IDs returned by `inspect` / `search`, or use `table:1` and `sectionIndex`.

### 2. No invented data or silently dropped extras

- `chart` inserts require `categories` and `series` (with one value per category in each series; scatter keeps its own rule). Missing data is no longer filled with placeholder figures, and missing `title` stays absent.
- `table` inserts with `rows` and no `headers` no longer add `Column 1 | Column 2`, and mismatched row widths are refused.
- `table` `addRow` refuses more cells than the row it copies.

**Action:** supply explicit `categories`, `series`, and matching row widths in your batch operations and chart JSON files.

### 3. Explicit units and cleaner options

- Lengths require a unit (`mm`, `cm`, `in`, `pt`, `tw`) or a whole number of twips (`0` needs no unit). Strings without a unit (such as `"1440"`), fractional numbers (`720.5`), and page margins from `1` to `30` without a unit are refused.
- `rollbackOnError` is removed; failed batches always roll back.
- Pass `template` only when creating a document (`new_document` / `create`), not in `compose_document` or `import_document`.

**Action:** add units to lengths, remove `rollbackOnError` from ops files, and move `template` to document creation.

### 4. Headers, footers, styles, and cover pages

- `headerFooter` refuses `{NUMPAGES}` (use `{pages}`) and writes words like `Page` literally.
- A `Heading 1` or `Heading 2` style-guide entry without a weight no longer removes bold (write `not bold` explicitly).
- Old `coverPage` designs (`modern_minimalist`, `corporate_navy`, `academic`, `executive`) and their sizing keys are removed; `coverPage` now draws the `report` or `proposal` cover.

**Action:** replace `{NUMPAGES}` with `{pages}`, add `not bold` where needed in custom style guides, and update `coverPage` calls to `template: "report"` or `"proposal"`.

### 5. Agent toolkit and metadata

- `createAgentToolkit` replaces `PathSandbox` with MCP folder roots, removes batch-level `trackChanges`/`author` and `new_document`'s `markdown`, and drops `createMcpAgentToolkit`.
- Unsaved-only keys (`headers`, `rows`, `listLevel`, and others) are removed from `node.metadata`.
- `Section.checksum` is removed.

**Action:** update `createAgentToolkit` callers to pass `{ roots: [...], profile: ... }`, move `trackChanges`/`author` onto individual operations, and stop reading removed metadata keys or `Section.checksum`.

### 6. Other strict checks

- Invalid bookmark names, `target` on picture/chart inserts, invalid `breakType`, `indent` on `setTableAlignment`, and paragraph styles applied with `match` are refused.
- Table `columns` and `index` count grid columns, not cells.
- Inserting `after` a paragraph that carries a section break now stays in that section.

### 7. Sanitize has one rule everywhere

Names, ids, document properties and picture data always go. Tracked changes, comments and macros go or stay only as you say (`profile: "recipient"`, or `revisions`, `comments`, `macros`); a document that has them and no choice is refused with `E_NEEDS_CHOICE`. The visible text changes only with `redactPii`; 0.5.4 redacted it by default in the MCP tool and the library.

**Action:**

- Command line: replace `--client-safe` with `--profile recipient --redact-pii`; `--keep-revisions` and `--accept-all-revisions` with `--revisions keep` and `--revisions accept`; `--keep-comments` and `--strip-comments` with `--comments keep` and `--comments remove`; `--allow-macros` and `--strip-macros` with `--macros keep` and `--macros strip`. Drop `--zero-retention`, and replace `--metadata-only` with your `--revisions` and `--comments` choices.
- MCP `sanitize_document` and `sanitizeDocxBuffer`: replace `acceptAllRevisions`, `stripComments` and `purgePII` with `revisions`, `comments` and `redactPii`.

### 8. Names in results, batches and errors

- A search returns `matches[].id` (`astra search --json` returned `hits`).
- A saved version is `commitId` (before: `oid`, `commitOid` or `historyId`).
- `maxSteps` is gone from batches, ops files and `execute_batch`.
- With `--json`, a command-line failure is `{ ok:false, code, error, remedy }`: `error` holds neither the code nor the remedy.
- A PDF that cannot be drawn fails with `E_RENDER`.

**Action:** rename these in your scripts and prompts, and remove `maxSteps`.

## Behavior changes to know about

### Conflict check before writing (`E_CONFLICT`)

In 0.5.4, saving over a file that another program or process modified outside the session overwrote those changes. In 0.6.0, `save_document`, `revert_document`, `redo_document`, TypeScript `Document.save`, Python `doc.save()`, and CLI edit commands refuse with `E_CONFLICT` and write nothing.

To handle `E_CONFLICT`:

- Reopen the file to work on the updated content,
- Save to another path (`outPath`), or
- Pass `overwrite: true` (`overwrite=True` in Python) to replace it. When history is enabled, the replaced version is saved first so it is one step back.

There is no file lock, so a change in the instant between check and write is not covered.

### History (undo) defaults

History defaults are unchanged in 0.6.0:

- **Assistant (MCP) and Python:** automatic on file saves.
- **Terminal (`astra`):** opt-in (`astra history <file> --init`).
- **TypeScript `Document`:** opt-in (`history: true`).
- **In-memory / low-level `DocxParser`:** no history.

### Assistant setup and MCP registration

You can now connect ASTra to installed AI assistants with `astra setup` or manage individual entries with `astra mcp add|remove|list <assistant>`. Settings files are backed up to `<file>.astra-backup` before changes.

- **opencode:** writes to `~/.config/opencode/opencode.json` (or `.jsonc`) under `mcp.servers` and migrates an entry from the older `mcp` key.
- **VS Code:** writes to `~/.copilot/mcp-config.json` (or `$COPILOT_HOME`).
- **npx:** `astra setup` refuses to register a temporary `npx` copy; install the standalone program or `npm install -g @attentionform/astra` first.

### Renders and network references

- Over MCP, `allowNetworkReferences: true` is refused unless the server has `ASTRA_ALLOW_NETWORK_REFERENCES=1`.
- Renders never load files of the computer that a document names, and a document whose references cannot be checked is not drawn (`E_SECURITY`).

### Server mode hardening

`astra serve --http` now:

- accepts only built-in template names in `new_document` (never a server file path),
- rejects weak tokens (under 24 characters, blank, or repeated), zero limits, and non-exact CORS origins,
- ignores inherited `ASTRA_EXTRA_DOC_ROOTS` and `ASTRA_ALLOW_NETWORK_REFERENCES` environment variables,
- keeps concurrency/session slots occupied if a timed-out request finishes in the background, and hides server paths in errors.

## Upgrade checklist

1. Update packages to `0.6.0` (npm, pip, standalone installer, or Docker image).
2. Run `astra doctor` to verify the validator and optional renderers.
3. Search your scripts and prompts for: `t_1` / `t_01` / `sec_2`, `rollbackOnError`, `{NUMPAGES}`, `modern_minimalist` / `corporate_navy` / `academic` / `executive`, `createMcpAgentToolkit`, `PathSandbox`, `Section.checksum`, `--client-safe`, `acceptAllRevisions` / `stripComments`, `hits`, `commitOid`, `maxSteps`, and unitless margins or lengths.
4. Ensure every `chart` insert provides `categories` and `series`, and every `table` row matches column width.
5. Handle `E_CONFLICT` in automation that shares files with other editors or processes.
6. If you use MCP with `opencode` or VS Code, rerun `astra mcp add <assistant>` (or `astra setup`).
7. Run your tests and `astra validate` on representative output documents.
