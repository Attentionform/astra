# Upgrade guide: 0.5.4 to 0.6.0

How to move from ASTra 0.5.4 to 0.6.0. Read every section that matches how you use ASTra.

## Before you upgrade

- **All packages move together to `0.6.0`:** `@attentionform/astra`, `@attentionform/astra-mcp-server`, `@attentionform/astra-engine`, and `@attentionform/ooxml-validator`. Update internal dependency ranges (`^0.5.4` does not admit `0.6.0`).
- **Node.js 22.19 or newer** is required for all npm packages.
- **Python is a new way in, and SDK-only:** `pip install attentionform-astra` (Python 3.10+) installs the SDK and, with it, the `attentionform-astra-validator` wheel. It adds no `astra` command; use the install script or npm for the CLI, MCP server, and skill. Alpine/musl Linux is not supported.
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
- A `headerFooter` without `sectionIndex` reaches every section except a full-bleed cover; before, on a report or proposal it went onto the cover only.
- A `Heading 1` or `Heading 2` style-guide entry without a weight no longer removes bold (write `not bold` explicitly).
- Old `coverPage` designs (`modern_minimalist`, `corporate_navy`, `academic`, `executive`) and their sizing keys are removed; `coverPage` now draws the `report` or `proposal` cover.

**Action:** replace `{NUMPAGES}` with `{pages}`, add `not bold` where needed in custom style guides, and update `coverPage` calls to `template: "report"` or `"proposal"`.

### 5. Node metadata in the TypeScript engine

- Unsaved-only keys (`headers`, `rows`, `listLevel`, and others) are removed from `node.metadata`.
- `Section.checksum` is removed.

**Action:** stop reading the removed metadata keys and `Section.checksum`.

### 6. Other strict checks

- Invalid bookmark names, `target` on picture/chart inserts, invalid `breakType`, `indent` on `setTableAlignment`, and paragraph styles applied with `match` are refused.
- Table `columns` and `index` count grid columns, not cells.
- Inserting `after` a paragraph that carries a section break now stays in that section.

### 7. Sanitize has one rule everywhere

Names, ids, document properties and picture data always go. Tracked changes, comments, macros and hidden text go or stay only as you say (`profile: "recipient"`, or `revisions`, `comments`, `macros`, `hiddenText`; on the command line `--hidden-text remove|keep`; in Python `hidden_text`). A document that has some and no choice for them is refused with `E_NEEDS_CHOICE` and left unchanged. `profile: "recipient"` removes hidden text too. The visible text changes only with `redactPii`; 0.5.4 redacted it by default in the MCP tool and the library.

Hidden text is text set to Hidden in Word, by itself or by its style, and hidden table rows.

**Action:**

- Command line: replace `--client-safe` with `--profile recipient --redact-pii`; `--keep-revisions` and `--accept-all-revisions` with `--revisions keep` and `--revisions accept`; `--keep-comments` and `--strip-comments` with `--comments keep` and `--comments remove`; `--allow-macros` and `--strip-macros` with `--macros keep` and `--macros strip`. Drop `--zero-retention`, and replace `--metadata-only` with your `--revisions` and `--comments` choices.
- MCP `sanitize_document` and `sanitizeDocxBuffer`: replace `acceptAllRevisions`, `stripComments` and `purgePII` with `revisions`, `comments` and `redactPii`.
- A script that sanitizes documents with hidden text must now say what to do with it: add `--hidden-text remove` or `--hidden-text keep` (`hiddenText`), or use the `recipient` profile.

### 8. Names in results, batches and errors

- A search returns `matches[].id` (`astra search --json` returned `hits`).
- A saved version is `commitId` (before: `oid` or `commitOid`), in history lists, save and revert results, and as the input that names a version to revert to.
- `preview_revert` (and `astra preview-revert --json`) returns the version it would restore as `commitId` (before: `targetOid`).
- `maxSteps` is gone from batches, ops files and `execute_batch`.
- With `--json`, a command-line failure is `{ ok:false, code, error, remedy }`: `error` holds neither the code nor the remedy.
- A PDF or page image that cannot be drawn fails with `E_RENDER` (a page image that LibreOffice could not draw was `E_VALIDATION`).

**Action:** rename these in your scripts and prompts, and remove `maxSteps`.

### 9. Mail merge fills the document

`astra batch --matrix` fills `{{column}}` in the document itself (body, tables, text boxes, headers, footers, footnotes and endnotes), as well as in the operations and in `--out`. The operations file may be left out, and a CSV value may span lines. A `{{name}}` in the document that has no column refuses the whole run, and nothing is written. Text styled as code stays as written.

```bash
astra batch letter-template.docx --matrix clients.csv --out "letter-{{client}}.docx"
```

**Action:** give the CSV a column for every `{{name}}` the document holds, or style text that must stay as typed as code. Remove operations that only replaced those placeholders.

### 10. Newsletter and report templates hold placeholders, not sample text

The built-in `newsletter` and `report` templates have no sample text outside a placeholder. Headlines, the pull quote, the table title and the key point are placeholders that `astra fill <file>` lists, and filling a heading updates its contents entry.

**Action:** fill these places with the `fill` operation by their listed names, rather than searching for the old sample sentences.

## Behavior changes to know about

### Conflict check before writing (`E_CONFLICT`)

In 0.5.4, saving over a file that another program or process modified outside the session could overwrite those changes. In 0.6.0, `save_document`, `revert_document`, `redo_document`, TypeScript `Document.save`, Python `doc.save()`, and CLI edit commands refuse with `E_CONFLICT` and write nothing.

To handle `E_CONFLICT`:

- Reopen the file to work on the updated content,
- Save to another path (`outPath`), or
- Pass `overwrite: true` (`overwrite=True` in Python) to replace it. When history is enabled, the replaced version is saved first so it is one step back.

There is no file lock, so a change in the instant between check and write is not covered.

### History (undo) defaults

- **Assistant (MCP):** automatic on file saves, as before.
- **Terminal (`astra`):** opt-in (`astra history <file> --init`), as before.
- **Python SDK:** automatic on file saves.
- **TypeScript `Document`:** opt-in (`history: true`).
- **In-memory documents and the low-level `DocxParser`:** no history.

### A stream that changes nothing writes nothing

`astra batch --stream` writes only when something changed. An empty stream, or one in which nothing changed, leaves the file, its backup and its history alone, and the closing `eof` line says `revision: 0`.

**Action:** do not count on the file being written again, or on a backup or history entry, after a stream that changed nothing.

### Assistant setup and MCP registration

You can now connect ASTra to installed AI assistants with `astra setup` or manage individual entries with `astra mcp add|remove|list <assistant>`. Settings files are backed up to `<file>.astra-backup` before changes.

- **opencode:** writes to `~/.config/opencode/opencode.json` (or `.jsonc`) under `mcp.servers` and migrates an entry from the older `mcp` key.
- **VS Code:** writes to `~/.copilot/mcp-config.json` (or `$COPILOT_HOME`).
- **npx:** `astra setup` refuses to register a temporary `npx` copy; install the standalone program or `npm install -g @attentionform/astra` first.

### Renders and network references

- Over MCP, `allowNetworkReferences: true` is refused unless the server has `ASTRA_ALLOW_NETWORK_REFERENCES=1`.
- Renders never load files of the computer that a document names, and a document whose references cannot be checked is not drawn (`E_SECURITY`).

## Upgrade checklist

1. Update packages to `0.6.0` (npm, pip, standalone installer, or Docker image).
2. Run `astra doctor` to verify the validator and optional renderers.
3. Search your scripts and prompts for: `t_1` / `t_01` / `sec_2`, `rollbackOnError`, `{NUMPAGES}`, `modern_minimalist` / `corporate_navy` / `academic` / `executive`, `Section.checksum`, `--client-safe`, `acceptAllRevisions` / `stripComments`, `hits`, `commitOid`, `targetOid`, `maxSteps`, and unitless margins or lengths.
4. Ensure every `chart` insert provides `categories` and `series`, and every `table` row matches column width.
5. Handle `E_CONFLICT` in automation that shares files with other editors or processes, and `E_NEEDS_CHOICE` in automation that sanitizes documents.
6. Check `batch --matrix` jobs: every `{{name}}` in the document needs a CSV column.
7. If you use MCP with `opencode` or VS Code, rerun `astra mcp add <assistant>` (or `astra setup`).
8. Run your tests and `astra validate` on representative output documents.
