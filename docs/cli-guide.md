# ASTra CLI Reference & Guide (`astra`)

The official user manual and command-line reference for ASTra.

The `astra` CLI provides a unified toolchain for headless document automation, CI/CD schema verification, batch editing, privacy sanitization, and multi-format export.

---

## Table of Contents

1. [Installation & Setup](#1-installation--setup)
2. [Global Flags & Pipeline Conventions](#2-global-flags--pipeline-conventions)
3. [Exit Code Contract & Shared Behavior](#3-exit-code-contract--shared-behavior)
4. [Command Reference](#4-command-reference)
   - [Document Inspection (`astra inspect`)](#41-document-inspection-astra-inspect)
   - [Schema Validation (`astra validate`)](#42-schema-validation-astra-validate)
   - [Atomic Batch Editing (`astra batch`)](#43-atomic-batch-editing-astra-batch)
   - [Privacy & Sanitization (`astra sanitize`)](#44-privacy--sanitization-astra-sanitize)
   - [Document Creation (`astra create`)](#45-document-creation-astra-create)
   - [Markdown Import (`astra import`)](#46-markdown-import-astra-import)
   - [Adding Markdown to an existing document (`astra compose`)](#461-adding-markdown-to-an-existing-document-astra-compose)
   - [Agent skill (`astra skill`)](#462-agent-skill-astra-skill)
   - [Multi-Format Export (`astra export`)](#47-multi-format-export-astra-export)
   - [Text Search (`astra search`)](#48-text-search-astra-search)
   - [Structure Normalization (`astra normalize`)](#49-structure-normalization-astra-normalize)
   - [Document Statistics (`astra stats`)](#410-document-statistics-astra-stats)
   - [Visual Page Rendering (`astra visual`)](#411-visual-page-rendering-astra-visual)
   - [Document History (`astra history`)](#412-document-history-astra-history)
   - [Preview Revert (`astra preview-revert`)](#413-preview-revert-astra-preview-revert)
   - [Revert to Recorded State (`astra revert`)](#414-revert-to-recorded-state-astra-revert)
   - [Redo Reverted State (`astra redo`)](#415-redo-reverted-state-astra-redo)
5. [CI/CD & Scripting Recipes](#5-cicd--scripting-recipes)
6. [Style Guides (house skin)](#6-style-guides-house-skin)

---

## 1. Installation & Setup

### Zero-Install via `npx`
Run any command immediately without global installation:

```bash
npx -y @attentionform/astra <command> [options]
```

### Global Installation
Install the standalone `astra` binary onto your system `PATH`:

```bash
npm install -g @attentionform/astra
astra --version
```

---

## 2. Global Flags & Pipeline Conventions

```text
Usage: astra [--json] [--verbose] [--office-version <version>] [--version] [--help] <command> [args]
  --office-version <version>  Office schema version every validation runs against: Office2007, Office2010, Office2013, Office2016, Office2019, Office2021 or Microsoft365 (default Office2019; also ASTRA_OFFICE_VERSION)

Commands (exit 0 ok · 1 operational failure · 2 usage):
  inspect  <docx> [--fidelity outline|compact|standard|full | --outline] [--section <id>] [--max-text <n>] [--width <n>] [--wrap] [--offset <n> --limit <n> | --around <id> [--window <n>]] [--max-tokens <n>] [--include comments|revisions|placeholders[,...]] [--review-offset <n>] [--review-limit <n>] [--revision <id>] [--comment <id>] [--no-legend] [--visual] [--page <n>] [--format png|jpeg] [--max-ratio <n>] [--max-uncompressed-bytes <n>] [--renderer auto|word|libreoffice] [--pdf-to-image auto|windows|poppler] [--allow-network-references] [--show-markup]
  validate <docx> [--max-errors <n>] [--max-ratio <n>] [--max-uncompressed-bytes <n>] [--style-guide <name|path>]
  sanitize <in.docx> <out.docx> [--profile recipient] [--revisions accept|keep] [--comments remove|keep] [--macros strip|keep] [--hidden-text remove|keep] [--redact-pii] [--replacement-author <name>] [--force]
  batch    <docx> [<ops.json|->] [--target-text <needle> --append <text>] [--append <text>] [--out <docx>] [--force] [--sequential|--no-sequential] [--no-validate] [--strict] [--no-history] [--schema [<action>]] [--max-ratio <n>] [--max-uncompressed-bytes <n>] [--dry-run] [--backup[=<path>]] [--matrix <vars.csv>] [--reproducible|--no-reproducible] [--author <name>] [--stream [--on-error abort|continue] [--max-errors <n>]] [--style-guide <name|path>]
  replace  <docx> "old text" "new text" [--all] [--track-changes] [--dry-run] [--out <docx>]
  append   <docx> "text" [--after "heading text"] [--track-changes] [--dry-run] [--out <docx>]
  fill     <docx> [--set name=value ...] [--set-image name=file ...] [--all] [--track-changes] [--dry-run] [--out <docx>]
  normalize <docx> [--out <docx>] [--force] [--dry-run] [--strict] [--no-history] [--backup[=<path>]]
  export   <docx> [--format html|markdown|md|pdf] [-o <outPath>] [--force] [--renderer auto|word|libreoffice] [--allow-network-references] [--show-markup] [--require-verified-toc]
  search   <docx> <query> [--regex] [--case-sensitive] [--section <heading>] [--scope body|comments|all] [--include-deleted] [--offset <n>] [--limit <n>]
  create   <out.docx> [--template <name|file>] [--allow-macros|--strip-macros] [--page-size <paper|WxH>] [--landscape] [--margins <length>] [--force] [--from-md <file.md>] [--var name=value]... [--allowed-dir <dir>] [--dollar-math] [--style-guide <name|path>]
  import   <file.md> [-o <out.docx>] [--template <name|file>] [--allow-macros|--strip-macros] [--page-size <paper|WxH>] [--landscape] [--margins <length>] [--force] [--allowed-dir <dir>] [--dollar-math] [--style-guide <name|path>]
  compose  <docx> <file.md|-> [--anchor <nodeId|start|end>] [--position before|after] [--replace-body] [--out <docx>] [--force] [--allowed-dir <dir>] [--dollar-math] [--style-guide <name|path>] [--strict] [--no-history] [--backup[=<path>]]
  skill    install --agent <claude|codex|gemini|opencode|antigravity|cursor|vscode|all> [--scope user|project] [--dir <folder>] [--force] | list | print [<file>]
  guide    list | show <name|path> | init <file.md> [--force]
  template list | preview <name> [--style-guide <name|path>] --out <page.png> [--force] | recipe <name>
  config   show
  doctor
  session  open <docx> | batch <sessionId> <ops.json|-> | save <sessionId> [--out <docx>] | close <sessionId> | call [<sessionId>] <tool> [<json>|-] | status | stop [--force]
  stats    <docx>
  visual   <docx> [--page <n>] --out <render.png> [--format png|jpeg] [--force] [--max-ratio <n>] [--max-uncompressed-bytes <n>] [--allow-macros] [--strip-macros] [--renderer auto|word|libreoffice] [--pdf-to-image auto|windows|poppler] [--allow-network-references] [--show-markup]
  history  <docx> [--init|--track|--record|--where|--export-original <out>|--restore-original] [--force] [--limit <n>] [--offset <n>]
  preview-revert <docx> [--steps <n>]
  revert   <docx> [--steps <n>]
  redo     <docx>
  help     <command>, or help <operation> for the keys and an example of a batch operation (insert, table, style, pageSetup and so on)
  mcp      [--allowed-dir <dir>] [options of astra-mcp-server]  (serve the tools to an agent on standard input and output)
  mcp      add <assistant|all> [--allowed-dir <dir>] | remove <assistant|all> | list  (put that server into the settings of an AI assistant)
  setup    [--assistants <names|all|none>] [--allowed-dir <dir>] [--no-skill] [--no-mcp] [--yes] | --remove  (connect ASTra to your AI assistants; asks when run in a terminal)
  update   [--check] [--version <x.y.z>] [--yes] [--this-only] | --notice on|off  (update every ASTra program on this computer; asks first)
  serve    --http [--host <addr>] [--port <n>] [--token-file <file>] [limits]  (the tools over HTTP for a web or mobile client; see https://github.com/Attentionform/astra/blob/main/docs/server-mode.md)
  --stdio-worker [--allowed-dir <dir>] [--max-documents <n>] [--max-memory-mb <n>] [--show-paths]  (a JSON-lines worker on standard input and output; see https://github.com/Attentionform/astra/blob/main/docs/worker-protocol.md)

Output carries real dates and ids by default. For byte-identical output pass --reproducible (or set ASTRA_REPRODUCIBLE=1 or SOURCE_DATE_EPOCH): timestamps, ids and docProps are then pinned to SOURCE_DATE_EPOCH else 1980-01-01Z. --author <name> sets the default author for tracked changes and comments that do not name one.

Every subcommand answers `--help` (exit 0); `batch --schema` prints canonical ops JSON.
Ops file for batch: { "operations": [ ... ], "sequential": true } or a bare [ ... ] array.
Batch shortcuts (no ops file, no ids): `--target-text <needle> --append <text>` replaces one text-matched node;
  lone `--append <text>` inserts a final paragraph. Both share the ops-file validation/rollback/exit codes.
Single edit = 1-item batch. Failed batches roll back and never write.
Sanitize removes metadata and keeps the text; a document with tracked changes, comments, macros or hidden text also needs --profile recipient, or --revisions/--comments/--macros/--hidden-text.
Create/import refuse to overwrite without --force; batch/compose/normalize/export/visual --out targets do too (exit 2 naming the file).
Inspect --visual adds spatial telemetry (<500 tok) + one headless page render (--page, PNG default, JPEG opt-in); missing renderer or Poppler degrades with E_DEPENDENCY hint.
Rendering: --renderer auto|word|libreoffice picks the DOCX-to-PDF program (auto is Word on Windows when it is installed, else LibreOffice, and LibreOffice again if Word fails; word is Windows only and never falls back), --pdf-to-image auto|windows|poppler picks the page-image program (Windows: auto tries the built-in renderer, then Poppler); env ASTRA_RENDERER, ASTRA_PDF_TO_IMAGE. Network references in a document are not loaded unless --allow-network-references (env ASTRA_ALLOW_NETWORK_REFERENCES=1). Without --show-markup, Word draws the content only (tracked changes as if accepted, no comments) and LibreOffice draws tracked changes, deleted text included, but no comments; --show-markup (env ASTRA_SHOW_MARKUP=1) draws tracked changes and comments in both. That view scales pages, and the output shows author names, deleted text and comments.
Visual renders the saved on-disk file (MCP visual_inspect renders session state incl. unsaved edits: save first for matching renders); inspect --visual is the same renderer as visual (alias: same --page/--format yields identical bytes).
```

A document that carries macro parts (a `.docm` or `.dotm`, or a `.docx` with a macro binary) is refused by every command that opens it, and the refusal names the parts. Pass `--allow-macros` to keep the parts as they are or `--strip-macros` to remove them; the two together are a usage error (exit 2). `inspect`, `validate`, `visual`, `batch`, `sanitize`, `stats`, `search`, `export` (HTML and Markdown), `normalize`, `history`, `preview-revert`, `revert` and `redo` take both flags. A result that keeps macro parts has to be named `.docm` or `.dotm` (`sanitize` and `normalize` check this before they write). A result without them is a plain document: `normalize --strip-macros` needs `--out <name>.docx`, and `revert` and `redo` (which write the file in place) refuse `--strip-macros` for a `.docm` or `.dotm`.

The following flags apply to every subcommand:

| Flag | Description |
|---|---|
| `--json` | Outputs machine-readable JSON on `stdout`. Human text and banners are suppressed. A failure is `{"ok":false,"code":"E_...","error":"...","remedy":"..."}`, with nothing on `stderr` unless `--verbose` is also given. |
| `--verbose` | Emits detailed timing, parse phases, and debug information on `stderr`. |
| `--version` | Displays current ASTra CLI version and exits with `0`. |
| `--help`, `-h` | Displays detailed usage and flag explanations for any subcommand. |

### Robust Shell Pipelines
When composing shell pipelines with `astra ... --json | jq`, use `set -o pipefail` in bash scripts so that non-zero exit codes from `astra` are preserved:

```bash
#!/usr/bin/env bash
set -euo pipefail

astra validate report.docx --json | jq '.ok'
```

---

## 3. Exit Code Contract & Shared Behavior

Every command uses the same exit codes, so scripts and CI jobs can rely on them:

| Exit Code | Classification | Trigger Scenario |
|:---:|---|---|
| **`0`** | **Success** | Operation completed successfully, document is valid. |
| **`1`** | **Operational Failure** | Target file missing, corrupted zip archive, schema validation failed, batch rolled back, or external tool timeout. |
| **`2`** | **Usage Error** | Unknown flag, invalid argument type, missing required positional, or refusal to overwrite without `--force`. |

### Behavior Shared by the CLI and the MCP Server

- **A save never adds a validation error:** Saving is refused with `E_VALIDATION`, and the original file is left untouched, when the result has a schema (ISO/IEC 29500) validation error that the file did not already have. A file that already had validator errors can still be saved when the save adds none; the CLI prints a note with the count. `--strict` refuses every save while the result still has validator errors.
- **Fail-closed operations:** Operations that mutate or export files (`batch`, `sanitize`, `export`) validate document integrity before writing to disk. Both `sanitize` and PDF `export` refuse invalid or schema-corrupted input upfront with exit code 1 (`E_VALIDATION`).
- **One sanitize rule:** the command line, `sanitize_document` and both SDKs remove and keep the same things by the same choices.
- **Paragraph borders:** `style` takes `borderTop`, `borderBottom`, `borderLeft`, `borderRight` and `borderBox` (all four sides; a single side given beside it wins). Each is `{ "style", "sz", "color", "space" }`, all optional: the line (`single`, `thick`, `double`, `dotted`, `dashed`, `dotDash`, `dotDotDash`, `triple`, `wave`, `dashSmallGap`, or `none` to remove it), its width in eighths of a point (default 12, which is 1.5 pt), its colour (default `CBD5E1`) and the distance to the text in points, 0 to 31 (default 1). A key you leave out takes its default, also when the paragraph already has that border. A rule under a title: `{ "action": "style", "target": "…", "borderBottom": { "sz": 24, "color": "1F4E79", "space": 8 } }`.
- **Fill, capitals, letter spacing and tab stops:** `style` takes `fill` (the paragraph's background, a colour, or `"none"`), `caps` and `smallCaps` (`false` turns them off over the style too), `letterSpacing` (twips or `"1pt"`; negative is tighter) and `tabStops` (`[{ "position": "432pt", "align": "right", "leader": "dot" }]`, measured from the left margin; the list replaces the paragraph's own, `[]` removes it). A label: `{ "action": "style", "target": "…", "fill": "1F3A5F", "color": "FFFFFF", "caps": true, "letterSpacing": "1pt" }`.
- **Spacing and indent units:** `spacingBefore`, `spacingAfter`, `indentLeft`, `indentRight`, `indentFirstLine` and `indentHanging` are in twips (20 per point, so `240` is 12 pt). A string in points such as `"12pt"` is accepted and converted; any other unit is refused. `lineSpacing` is a separate unit, in 240ths of a line (`240` = single, `360` = 1.5).
- **Making and changing styles:** `namedStyle` with `operation:'create'` makes a style and `operation:'modify'` changes one that the sheet has, a built-in one such as `Heading 1` too. `properties` takes the keys of `style` (`bold`, `italic`, `color`, `fontSize`, `fontFamily`, `caps`, `letterSpacing`, `alignment`, `spacingBefore`, `spacingAfter`, `lineSpacing`, `indentLeft`, `indentFirstLine`, borders, `fill`, `tabStops`, `keepWithNext`, `pageBreakBefore`), but not `match`; an indent is a length (`"36pt"`), not a share of the page, because a style has no page. `kind` is `paragraph` (default) or `character`, which takes run keys only. `basedOn` names the style it builds on (`Normal`, or `DefaultParagraphFont` for a character style) and `next` the paragraph style that follows. A taken name, a style that does not exist, a `basedOn` that goes round in a circle and a key that does not fit the kind are refused and change nothing. Put the style on paragraphs with `operation:'apply'`, and on words with `apply` and `match`.
- **Character styles:** `insert` with `type:'paragraph'` takes `characterStyle`, a character style of the document such as `Strong` or `Emphasis`, for all of the new text. To style only some words, use `namedStyle` with `operation:'apply'` and `match`: `{ "action": "namedStyle", "operation": "apply", "styleName": "Strong", "target": "…", "match": "Client:" }`. A name that is not a character style of the document is refused with the list of those it has.
- **Numbered headings:** `list` with `operation:'create'` and `listType:'outline'` numbers 1, 1.1, 1.1.1. Target the headings; each takes the level of its heading style, and `level` overrides it. Later calls go on in the same numbering, and `start` begins at another number. It also numbers ordinary paragraphs, as clauses of a contract are numbered.
- **Bookmarks:** `bookmark` with a `target` and a `name` holds that paragraph or table. With `at:'start'` or `at:'end'` it marks only that point and holds no text; for a table, the mark goes into its first or last paragraph.
- **Contents field:** `field` with `operation:'insertTOC'` builds the entries from the headings, so the document needs at least one. With `placeholderText` it writes no entries: the field shows that text until Word builds the contents (right-click, Update Field), and no heading is needed. Use it for a document whose headings are still to be written.
- **Table header bold:** `insert` with `type:'table'` makes the header row bold by default. Pass `headerBold:false` (flat or in `params`) to turn it off, or set `- Header Bold: false` under `## Tables` in a style guide. An explicit value beats the guide.
- **Unknown settings are refused:** An operation that carries a setting it does not read, for example `bold` inside `params` of a table `updateCell`, is refused with `E_VALIDATION` (exit code 1) before anything is applied. The message names the setting and the ones the operation accepts: `unknown parameter "bold" for table updateCell; allowed: …`.
- **Style operation refusal:** A `style` operation must set at least one style property, and border configurations read only `style`, `sz`, `color` and `space`. Submitting a style operation without properties or with unrecognized attributes is refused with `E_VALIDATION`.
- **History safety checks:** History commands (`history`, `preview-revert`, `revert`, `redo`) strictly refuse any history directory whose `.git` entry is a redirect file with error code `E_IO`.
- **Atomic batch execution:** A batch is all or nothing. If any operation fails, the whole batch is rolled back and the file remains untouched. Take node IDs from a fresh `inspect` or `search`. A new paragraph or table has the id that the saved file gives it, so the id from one call still works after saving and reopening. An id that you chose yourself (`id` on an operation) lasts only for the session.

---

## 4. Command Reference

### 4.1 Document Inspection (`astra inspect`)

Inspects the internal structure of a `.docx` file using Token-Optimized Outline Notation (TOON).

The output starts with a legend that explains the columns. `--no-legend` leaves it out (there is no `--omit-legend`; an unknown flag exits with code 2).

```bash
# Basic inspection with standard fidelity
astra inspect report.docx

# High-density compact view for AI prompts
astra inspect report.docx --fidelity compact

# Deep inspection of a specific section
astra inspect report.docx --fidelity full --section sec_root

# Enable visual layout telemetry and headless PNG rendering
astra inspect report.docx --visual --format png
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--fidelity` | `outline\|compact\|standard\|full` | Detail tier (default: `standard`). `outline` lists headings only; `full` requires `--section`. |
| `--outline` | | Same as `--fidelity outline`: one row per heading with its level and the headings above it. A heading is a body paragraph whose own style id contains `heading`, `title` or `subtitle`; `Heading4` is level 4, `Subtitle` 2, `TOCHeading` 1; a custom style such as `Kapitel` is not listed. |
| `--section <id>` | `string` | Restrict outline to a specific section ID. |
| `--max-text <n>` | `number` | Truncate node text display at `n` characters (1–10,000). |
| `--width <n>` | `number` | Wrap text column to `n` columns with hanging indent. |
| `--wrap` | `flag` | Wrap automatically to terminal width. |
| `--visual` | `flag` | Compute 2D layout telemetry and generate headless page images. |
| `--format` | `png\|jpeg` | Image format for visual rendering (default: `png`). |
| `--renderer` | `auto\|word\|libreoffice` | With `--visual`: the program that turns the document into a PDF. See [Rendering programs](#rendering-programs-and-network-references). |
| `--pdf-to-image` | `auto\|windows\|poppler` | With `--visual`: the program that turns the PDF into page images. |
| `--allow-network-references` | `flag` | With `--visual`: let the renderer load content from network locations the document names (default: not loaded). `--no-allow-network-references` keeps them off even when the environment allows them. |
| `--show-markup` | `flag` | With `--visual`: draw tracked changes and comments in the page images (default: Word draws content only, LibreOffice draws tracked changes but no comments). Env `ASTRA_SHOW_MARKUP=1`. `--no-show-markup` overrides the variable. See [Tracked changes and comments in renders](#tracked-changes-and-comments-in-renders). |
| `--json` | `flag` | Emit structured JSON output containing rows, styles, and telemetry. |

---

### 4.2 Schema Validation (`astra validate`)

Validates internal XML parts against the ISO/IEC 29500 / ECMA-376 schema gate using `@attentionform/ooxml-validator`.

```bash
# Human-readable validation output
astra validate contract.docx

# Structured JSON for CI/CD test gates
astra validate contract.docx --json
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--max-errors <n>` | `number` | Most errors listed by `--json` (1 to 5000, default 500). |
| `--max-ratio <n>` | `number` | Zip-bomb compression ratio limit (default: `100`). |
| `--max-uncompressed-bytes <n>` | `number` | Zip-bomb uncompressed size ceiling (default: `209715200`). |
| `--style-guide <name\|path>` | `string` | House style for this run: bundled guide (`corporate\|default\|legal\|technical`) or path to a style-guide.md file (never blocks the save). |

**JSON Output Example:**
```json
{
  "ok": true,
  "file": "contract.docx",
  "errors": [],
  "requestedOfficeVersion": "Office2019",
  "office": "Office2019"
}
```

`validate` judges the file as a save would write it: children that are out of schema order (for example `w:pBdr` after `w:spacing` in a paragraph's properties) are put in order first, then the result is checked. When that save would repair something, the command still says `VALID` but adds one `would-be normalize: ...` line per repair (and `pendingNormalizations` in the JSON), the same list `astra inspect` and `astra normalize --dry-run` print. Run `astra normalize` to write the repaired file. `w:tblHeader` accepts no value, `on` or `off`; the validator reports `true`, `1`, `false` and `0` there.

With `--style-guide`, the JSON envelope adds `styleGuide` (compact summary) and extends `styleWarnings` with one `guide-parse` entry per guide-parse note (human `STYLE`/`STYLE-NOTE` lines stay too; see §6 for the diagnostics contract).

---

**Office 2007.** With `--office-version Office2007`, a document with tables reports errors such as `The '…:firstRow' attribute is not declared` on `w:tblLook`. Office 2010 added those attributes; Word 2010 and later write them too, and they carry the look of the table, so ASTra keeps them. Validate with the default (`Office2019`) unless you have to target Word 2007.

**Tables by number.** `astra inspect` marks the nth table of the body with `[table:n]`. Wherever an id is asked for (an ops file, `--anchor`, `--around`), `table:2` or `table:2:r1c3` names it. The number is read when the command runs, so in a script keep using the id, and name a table that the same batch makes by the `id` its insert gives it. Tables inside tables and in headers or footers have no number.

### 4.2.1 Editing without an ops file (`astra replace`, `astra append`, `astra fill`)

The three common edits need no JSON and no ids. They run as a batch: the same checks, all or nothing, and the same history.

```bash
# Replace text in the body, tables, headers and footers; the formatting stays
astra replace contract.docx "New York" "Delaware"
# More than one match is refused and listed, unless you ask for all
astra replace contract.docx "Acme" "Globex" --all

# Add a paragraph at the end, or at the end of the section under a heading
astra append report.docx "Approved by the board."
astra append report.docx "A second risk." --after "Risks"

# See what a template left to fill in, then fill it
astra fill proposal.docx
astra fill proposal.docx --set title="Q3 Proposal" --set client="Acme"
```

`append` writes in Body Text where the section does, as the built-in templates do. All three take `--dry-run`, `--track-changes`, `--author`, `--out`, `--force` and `--backup`. `replace` matches capitals exactly, in the body, headers, footers, footnotes, endnotes and tables. `fill` takes the slot, the whole label or the first words of a label as the name (a place that has a name of its own answers to that name alone, so two `[Date]` places with different names are told apart); a place that has a name of its own is the one that the name means, so a paragraph that only says `[Date]` does not make `date` ambiguous and stays to be filled by its own words; a name that stands for several places that only have words needs `--all`, or names one of them as `name@place` (`--set date@t_3F2A9C1B:r2c3="1 May"`). To make a placeholder of your own, add `placeholder` to a `style` (`{"action":"style","target":"<id>","match":"Acme Ltd","placeholder":{"name":"client"}}`, without `match` the whole paragraph) or to an inserted paragraph; `true` instead of `{"name"}` leaves it to be filled by its words. In a batch, filling is one operation: `{"action":"fill","values":{"title":"Q3 Proposal","client":"Acme"},"all":true}`.

**Picture places (logos).** A picture can be a place that someone puts their own picture into. `{"action":"image","operation":"insert","anchor":"end","sample":"logo"}` puts a sample logo in the place `logo`; `placeholder:{"name":"..."}` names another place, also on a picture from `filePath` or `fileData`, and `sample` stands instead of those two. Fill it by any of these:

```bash
astra fill letter.docx                              # lists: --set-image logo=<file>  sample picture
astra fill letter.docx --set-image logo=logo.png    # the file is read wherever it is
```

In a batch: `{"action":"fill","values":{"logo":{"filePath":"logo.png"}}}` (or `fileData`; a file path stays inside the allowed folder), or `{"action":"image","operation":"replace","target":"<paragraph id or cell>","filePath":"logo.png"}` for the picture at one target. Word's "Change Picture" works too. The new picture fits inside the size of the place and keeps its proportions, and the place stays, so it can be replaced again. All the places of one name (a cover and a header) are filled together without `all`; `logo@<target>` fills one. `inspect` counts a place as left to fill while it holds the sample, and with the placeholders listed it shows every place with its target, mark and whether it still holds the sample. A picture value for a text placeholder, or a text for a picture place, is refused. With Track Changes the old picture stays, marked deleted. A picture goes into a table cell by its cell address as `anchor` (`table:1:r1c1`, for example a logo in a cover band); a cell with only an empty paragraph takes the picture in its place.

### 4.3 Atomic Batch Editing (`astra batch`)

Applies atomic operations with full schema validation and rollback protection. If any operation fails, the document reverts to its pre-operation snapshot.

```bash
# 1. Quick paragraph append (no ops file required)
astra batch report.docx --append "New concluding paragraph."

# 2. Targeted paragraph replacement by needle text
astra batch report.docx --target-text "Draft v1" --append "Final Approved"

# 3. Apply an operations JSON file
astra batch report.docx ops.json --out updated_report.docx

# 4. Stream operations via stdin
cat ops.json | astra batch report.docx -

# 5. Continuous streaming mode with error policy
cat stream.jsonl | astra batch report.docx - --stream --on-error continue --max-errors 5
```

**Batch Operations File Syntax (`ops.json`):**
```json
[
  {
    "action": "replace",
    "target": "3FC95CAC",
    "text": "1. Executive Summary (Updated for Q4)"
  },
  {
    "action": "insert",
    "type": "paragraph",
    "anchor": "3FC95CAC",
    "position": "after",
    "text": "Net retention grew to 118% in Q4."
  }
]
```

**Changing part of a paragraph.** `replace` with `find` changes only that text and leaves the rest as it is. `text` is what takes its place (an empty string deletes the match). The target is a paragraph, a table cell (`<tableId>:r<row>c<col>`), a table id, or `document` for every paragraph and cell of the body.

**Adding to a cell.** `insert` takes a cell address as `anchor`, for a paragraph or a table: `{"action":"insert","type":"paragraph","anchor":"table:1:r1c1","text":"1 Main Street"}` adds a paragraph at the end of the cell, `position:"before"` at its start, and `…:r1c1:p2` places it before or after that paragraph. A table there takes the width of the cell. For a new table, a cell of `headers` or `rows` may be a list of texts, one paragraph each: `"rows":[[["From","Acme Ltd","1 Main Street"],"…"]]`.

**The look of a new table.** `insert type:"table"` takes `tableStyle`, `widths` (twips, one for each column), `columnAlign` (`["left","right"]`, one for each column) and `borders:"none"` for a table without lines. For one cell's lines or one side, use `table` with `operation:"setBorder"` afterwards.

**Text in cells.** `insert`, `table` `updateCell` and `addRow` read the same inline marks: `**bold**`, `*italic*`, `~~strike~~`, `` `code` ``, links, `<sup>`, `<sub>`, `<u>` and `\(formula\)`. Write `\*` or `\_` for the character itself. Plain text given to `updateCell` keeps the formatting of the words that stay. `mergeCells` keeps the text of every merged cell and warns when that stacks several texts.

**Rows, columns and blocks.** `t_3F2A9C1B:r2` is a row, `t_3F2A9C1B:c3` a column and `t_3F2A9C1B:r2c1-r5c3` a block of cells; `table:1:r2` names the table by number. `style`, `setCellShading`, `setCellTextColor`, `setCellAlignment` and `setVerticalAlign` take them as `target`. With `match`, the four cell operations change only the cells whose text holds it, so `{"action":"table","operation":"setCellShading","target":"table:1","match":"✓","fill":"E6E6E6"}` shades every ticked cell. `style` with `match` looks in every cell of the target, and `regex:true` reads `match` as a regular expression, so `{"action":"style","target":"table:1","match":"\\[\\d+\\]","regex":true,"matchAll":true,"color":"1F4E9C"}` colours every citation of a table.

**Table styles.** `tableStyle:"Booktabs"` on insert, or `namedStyle` `apply` with a table as `target`, gives the look of printed papers. `namedStyle` `create` with `kind:"table"` takes `tableBorders`, `headerRow` and `bandFill`. Applying a table style clears lines and shading set on the cells.

**Page numbers per section.** `pageSetup` with `sectionIndex` and `pageNumberStart` gives a section's first page its number (`"continue"` runs on from the section before). `{pages}` in a header or footer counts the pages of the numbering it is in, so front matter can read `ii of iv` (`numberFormat:"lowerRoman"` on `headerFooter`) and the body `Page 1 of 12`. A header or footer that both inherit is given to the later section as a copy of its own.

**A cover page for any document.** `{"action":"coverPage","template":"report","title":"Harbour Redevelopment","subtitle":"A plan for the east quay","client":"Northwind Ltd","author":"Ada Okafor","date":"12 December 2026"}` puts the cover of the `report` template (a band across the page with the logo, the title and the subtitle) or of the `proposal` template (white at the left, the accent colour at the right) before the first paragraph, in a section of its own that reaches the edge of the paper; the rest of the document keeps its page. It is drawn with the operations that the template draws its own cover with (`astra template recipe report` prints them), so the cover is the template's cover. Only `title` is needed; a value that is left out stays a place that `fill` takes later (the date is not made up). The logo of the style guide goes into the logo place. The styles of the cover are added to a file that has none of them. A document that already has a cover (made from the report or proposal template) is refused with the way to fill its places instead. The old designs and their spacing keys are gone.

**A cover that reaches the edge of the paper.** `{"action":"pageSetup","sectionIndex":1,"bleed":true}` sets every margin of the section to 0 and keeps no room for a header or footer, so a table that is as wide as the paper (`width:"page"`) and starts at the top fills the top of the page, in Word as in LibreOffice. Word otherwise keeps a line for an empty header and moves the text down by it. `bleed` gives the section an empty header and footer of one point: a section that has a header or footer with words in it is refused (remove it first), so no header is lost without a word. Name the section of the cover with `sectionIndex`; without it every section is changed. Give `bleed` not with `margins`; give `margins` in a later `pageSetup` to bring the margins back.

```json
{ "action": "replace", "target": "3FC95CAC", "find": "Q3", "text": "Q4" }
{ "action": "replace", "target": "3FC95CAC", "find": "Q3", "occurrence": 2, "text": "Q4" }
{ "action": "replace", "target": "document", "find": "Acme", "all": true, "matchCase": false, "text": "Globex" }
```

The match runs across runs and keeps the formatting around it. Text that a tracked deletion removed is not matched, and with tracked changes on only the changed characters are marked. When `find` occurs more than once, pass `occurrence` (from 1) or `all: true`; otherwise the operation is refused and says how many matches it found. No match is an error. The result says how many occurrences it replaced. `preserveFormatting: false`, `resetStyle` and `fontSize` do not apply with `find`.

`"target": "document"` reaches what Word's Replace All reaches: the body and its tables, the headers and footers that a section uses, the footnotes and the endnotes. The matches are counted in that order, and the result says which of those parts besides the body changed. With `"markdown": true`, a link cannot be written into a header, footer or note.

**Headers and footers.** `replace`, `style`, `delete` and `insert` (a paragraph, with the id as `anchor`) take the id of a header or footer paragraph, which `astra search` and `astra inspect` print. `inspect` lists them after the body rows, one line per paragraph, such as `footer default, section 2: 76055F16 [Footer] "Confidential\tPage 1 of 1"`; `--json`, `inspect_document` and `Document.read` give the same list as `headersAndFooters`. This works on the first-page and even-page variants too, and a field such as a page number stays. When several sections share the header or footer, the result says which, because the edit shows in all of them. A new paragraph is reported with its id. A header or footer can hold a place that `fill` takes: `headerFooter` with `operation:"set"`, `text`, `placeholder` (`true`, or `{"name":"surname"}`) and `match` (the words of the text that are the place; all the text when left out) writes the text and marks those words, so `{"action":"headerFooter","operation":"set","targetType":"header","text":"Surname / {title} / {page}","alignment":"right","placeholder":{"name":"surname"},"match":"Surname"}` leaves a running header whose surname `fill` sets. `match` without `placeholder`, and words the text does not have, are refused.

**Footnotes, endnotes and tables inside tables.** A paragraph there is named by the id `astra search` prints for it. `replace`, `style`, `namedStyle` and `clearFormat` take that id; a note keeps its paragraphs, so `insert` and `delete` do not act on one. `fill`, `astra fill` and `astra replace` reach the text there. `footnote` and `endnote` take a paragraph or a table cell (`table:1:r2c1`) as `anchor`.

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--append <text>` | `string` | Inserts a new final paragraph into the document. |
| `--target-text <str>` | `string` | Locates first paragraph containing `<str>` to update with `--append`. |
| `--out <docx>` | `string` | Output target file path (defaults to in-place edit). |
| `--dry-run` | `flag` | Validates operations without modifying files on disk. |
| `--backup[=<path>]` | `string` | Creates a `.bak` backup copy prior to mutation. |
| `--stream` | `flag` | Enables line-delimited JSONL streaming mode. The file is written only when something changed: an empty stream, or one that changes nothing, leaves the file, its backup and its history alone (`revision: 0` in the closing line). |
| `--on-error` | `abort\|continue` | Error policy for streaming mode (default: `abort`). |
| `--max-errors <n>` | `number` | Consecutive error ceiling before stream terminates (default: `10`). |
| `--matrix <file.csv>` | `string` | Mail merge: one output per CSV row. `{{column}}` is filled in the document (body, tables, headers, footers, notes), in the operations and in `--out`. The ops file may be left out. Text styled as code is left as written, and a `{{name}}` in the document with no column refuses the run. A quoted value may span lines; a quote inside an unquoted value is a plain character; empty rows are skipped. In `--out`, a `/`, `\\` or `:` in a value becomes `-`, and the run says so. |
| `--reproducible` | `flag` | Pins timestamps, ids and RSIDs to `SOURCE_DATE_EPOCH` (else 1980-01-01Z) so the same input gives byte-identical output. Off by default. |
| `--no-reproducible` | `flag` | Forces real dates and ids even when `ASTRA_REPRODUCIBLE` or `SOURCE_DATE_EPOCH` is set. This is the default. |
| `--author <name>` | `string` | Default author for tracked changes and comments that do not name one (also `ASTRA_AUTHOR`). An operation's own `author` wins. |
| `--style-guide <name\|path>` | `string` | House style for this invocation (bundled `corporate\|default\|legal\|technical` or guide `.md` path; a file that you name is read wherever it is). Applies table/header-text/chart/callout/code defaults where ops omit params; explicit params still win. `--json` carries its summary plus guide-parse notes as `styleWarnings` (see §6). |

**Style operations & validation:** A `style` operation must set at least one style property, and border configurations read only `style`, `sz`, `color` and `space`. Submitting a style operation without properties or with unrecognized attributes is refused with `E_VALIDATION`.

**Atomic rollback & session scope:** A batch is all or nothing. If any single operation in a batch fails schema validation or execution, the entire batch rolls back and leaves the file untouched. Take node IDs from a fresh `inspect` or `search`. A new paragraph or table has the id that the saved file gives it, so the id from one call still works after saving and reopening. An id that you chose yourself (`id` on an operation) lasts only for the session.

**Callout op shape** (also in `astra batch --schema` as `callout_insert`):
```json
{ "action": "callout", "anchor": "<nodeId>", "position": "after", "theme": "amber", "title": "Field note", "text": "Callout body" }
```
`theme` is optional (`indigo|emerald|amber|slate|rose`); omitted inherits the session/`--style-guide` default. `title` is optional.

**Colour and size fields.** A value is checked when the call is made, and the error names the field and the accepted forms. A colour is six hex digits with an optional `#` (`FF0000`, `#ff0000`), or one of ten names that map to a fixed value: `red` FF0000, `green` 008000, `blue` 0000FF, `black` 000000, `white` FFFFFF, `yellow` FFFF00, `orange` FFA500, `gray` and `grey` 808080, `purple` 800080 (CSS basic colours, not Word's palette). Names and `auto` ignore case, and surrounding spaces are ignored.

**Tables and pictures in headers and footers.** `insert` with `type:"table"` or `type:"image"`, and `image` `insert`, take `target:"header"` or `target:"footer"`, with `pageType` (`default`, `first`, `even`) and `sectionIndex`. Without `sectionIndex` the content goes into the first section after a full-bleed cover, and the result warns when a later section has its own header or footer. The content goes after what the header or footer already has (an `anchor` is not used), so write its text with `headerFooter` `set` first if you want both. A picture takes `x`, `y`, `relativeTo` and `wrapMode` as in the body, and a table `width` and `indent`. A `headerFooter` `set` with text afterwards replaces the whole header, the table or picture included.

A table of a header or footer is named `header:table:1` or `footer:table:1` (`header.first:table:1` for the first page, `.even` for even pages), and its cells `header:table:1:r1c2`. The insert that makes one says its address. `table`, `style`, `namedStyle`, `clearFormat` and `replace` take it, so a banner is a table with `width:"page"`, filled with `setCellShading` and styled as a table of the body is. Where sections have headers of their own, the address means the header of the first section that has one for those pages.

```json
{ "action": "image", "operation": "insert", "target": "header", "pageType": "first", "filePath": "logo.png", "width": "30mm", "altText": "Company logo", "x": "right", "y": "10mm", "relativeTo": "page" }
```

**Sizes that follow the page.** A recipe written with these fits any paper and margins, because the numbers are worked out from the section that the content is in (in a table cell, from the cell).

| Value of `width` | Meaning |
| --- | --- |
| `"text"` | As wide as the text area. |
| `"page"` | As wide as the paper. A table then starts at the left edge of the paper and reaches the right one. |
| `"50%"` | A share of the text width. |
| `"120mm"` | A length (`mm`, `cm`, `in`, `pt`, `tw`). |
| a number | The unit of the operation: twips for a table, EMU for a picture. |

`width` goes on `insert` `type:"table"`, `table` `setTableWidth` (where `"text"` or `"column"` is the text column the table stands in) and `image` (the height follows the picture's shape when you give none; add `x:0, relativeTo:"page"` to run a picture from the paper's edge). Table `widths` may be shares that add up to 100%, such as `["30%","70%"]`. `indent` on `insert` `type:"table"` and on `setTableAlignment` sets the table's distance from the left margin, and a minus value goes into the margin. The paragraph indents of `style` take a share such as `"10%"`, and `indentLeft` and `indentRight` take `"margin"`: the margin of that side, which lines text in a page-wide band up with the body.

**Picture position.** `image` insert, `reposition` and `setWrap` take `x` and `y`, and `insert` with `type:"image"` does too. `x` is `left`, `center`, `right` or a distance; `y` is `top`, `center`, `bottom` or a distance. A distance is a number of EMU (as `width` is) or a length such as `"20mm"`; a minus value goes past the starting edge. They count from inside the margins, or from the paper with `relativeTo:"page"`; a `y` distance on a new floating picture without `relativeTo` counts from the margin too. An axis you leave out stays as it is. A picture that is inline has no position, so asking for one makes it `square` unless `wrapMode` names another wrap.

**Palette names.** A colour field also takes the five names of a style guide's palette, so that the same operations follow any guide. The guide is the one given to the call that runs the operation; a name it leaves out, or no guide, gives the colour of the built-in default.

| Name | Guide key | Without a guide |
| --- | --- | --- |
| `primary` | `Primary` | 1E3A8A |
| `secondary` | `Secondary` | 0284C7 |
| `accent` | `Accent` | D97706 |
| `neutral-dark` | `Neutral Dark` | 1E293B |
| `neutral-light` | `Neutral Light` | F8FAFC |

| Field | Accepted | What a bad value does |
| --- | --- | --- |
| `style` `color` | hex, a name, `auto` | Refused at the call. |
| `style` `highlight` | `yellow`, `green`, `cyan`, `magenta`, `blue`, `red`, `darkBlue`, `darkCyan`, `darkGreen`, `darkMagenta`, `darkRed`, `darkYellow`, `darkGray`, `lightGray`, `black`, `white`, or `none` (removes the highlight) | Refused at the call. |
| `style` `fontSize` / `sz` | half-points as a number (`24` is 12 pt) or points as a string (`"12pt"`), at most 1638 pt (3276 half-points) | Refused at the call. |
| `pageBorder` `color`; `insert` `color` (rule and border blocks); `style` border `color` | hex, a name, `auto` | Refused at the call. |
| `pageBorder` `sz`; `table` `sz`; `sz` in a `style` border config (`borderBox`, `borderTop`, ...) | whole number of eighths of a point (`8` is 1 pt), 1 to 96; a string such as `"12pt"` is not a border width | Refused at the call. The nested `params` of a `table` operation are free-form in the schema, so the same limit is checked where the width is written; the error is then raised when the operation runs. |
| `table` `fill`, `headerFill`, `textColor` | hex or a name (not `auto`) | Refused when the operation runs; the batch rolls back. |
| `table` `color` (`setBorder`, `setCellTextColor`) | hex, a name, `auto` | Refused when the operation runs; the batch rolls back. |
| chart series `color` | hex or a name | Not refused: any other value is replaced by the style guide's palette colour when a guide is set; without a guide the validator rejects the saved file and nothing is written. |
| `watermark` `color` | hex or a name | Not refused: any other value is replaced by `D1D5DB` (light grey). |
| `pageBorder` `fontSize` | accepted and ignored (the border width is `sz`) | Not used. |

---

### 4.4 Privacy & Sanitization (`astra sanitize`)

Writes a copy of a document without what it carries unseen, before you send it to someone.

```bash
# For a recipient: accept tracked changes, remove comments, macros and hidden text
astra sanitize internal_draft.docx for_client.docx --profile recipient

# The same, and replace emails and phone numbers in the text with [redacted]
astra sanitize internal_draft.docx for_client.docx --profile recipient --redact-pii

# A redline for the other side: keep the tracked changes, remove the comments
astra sanitize internal_draft.docx redline.docx --revisions keep --comments remove
```

**Always removed:** author names, edit-session ids, document properties (title, subject, keywords, description, category, status, company, manager, template name, editing time and all custom properties), dates, picture metadata, the preview picture, document variables, the path of an attached template, and the properties of embedded workbooks. Also printer settings, the mail-merge source, comments in the XML, computer paths in the names and descriptions of pictures, and data stored beside the document (`customXml`) that no content control shows (the sources of a bibliography stay; in the data that stays, email addresses, phone numbers and author fields are removed). The visible text is not changed.

**Left for you to judge:** descriptions of pictures, what fields such as `AUTHOR` or `FILENAME` last showed, embedded files, and data inside TIFF, EMF and WMF pictures. The command lists what it finds (`report.stillHolds` with `--json`).

**Removed only with `--redact-pii`:** personal data in the text, in the cells of embedded workbooks, and in the addresses of links and fields (a `mailto:` link keeps its address without this flag). Names inside ordinary text are never detected, so read a document before you send it.

**Said by you:** a document that holds tracked changes, comments, macros or hidden text is refused until you say what to do with each. Nothing is written, the exit code is 1, and the error (`E_NEEDS_CHOICE`) counts what was found. With `--json` it also has `found` and `requiredOptions`.

| Flag | What it does |
|---|---|
| `--profile recipient` | `--revisions accept --comments remove --macros strip --hidden-text remove`. A flag given beside it wins. |
| `--revisions accept\|keep` | Accept all tracked changes (deleted text goes), or leave them. A kept deletion is still readable in the file. |
| `--comments remove\|keep` | Remove every comment, or keep them. Kept comments lose their authors and the commenters' account ids. |
| `--macros strip\|keep` | Remove macros and active content, or keep them (the output must be named `.docm` or `.dotm`). |
| `--hidden-text remove\|keep` | Hidden text is text set to Hidden in Word, by itself or by its style, and hidden table rows. `remove` also takes what only that text led to: its footnote, link address or picture. Field instructions, such as index entries, stay. |
| `--redact-pii` | Replace email addresses, phone numbers, US Social Security numbers and card numbers in the text with `[redacted]`, also in kept tracked text and comments. It does not look for names, postal addresses or other national ID numbers. |
| `--replacement-author <name>` | Write this name over tracked-change and comment authors. |
| `--force` | Replace the output file when it exists. |

**Links that carry personal data go.** With `--redact-pii`, a link to a mail address or a phone number (`mailto:`, `tel:`, `sms:`, `callto:`, `fax:`), or a web link with an email address in it, is removed with its target; the link text stays, redacted like the rest.

Accepting can fail: when tracked-change markup cannot be resolved safely, the command exits 1 with `E_VALIDATION`, names the part, and writes nothing. A comment anchored on text that accepting removes goes with that text, as in Word.

**The same rule everywhere.** `sanitize_document` (MCP), `Document.sanitize` (TypeScript) and `doc.sanitize` (Python) remove and keep the same things by the same choices.

**Input validation:** `sanitize` refuses invalid input with exit code 1 (`E_VALIDATION`) and writes nothing.

**History:** the `.astra` folder beside a file keeps earlier versions. Sanitizing does not remove them; do not ship that folder.

---

### 4.5 Document Creation (`astra create`)

Creates a new `.docx` document from one of the built-in templates.

```bash
# Create an executive report
astra create quarterly_report.docx --template report

# Create a clean blank document
astra create scratch.docx --template blank

# Compile directly from Markdown during creation
astra create spec.docx --template blank --from-md spec.md

# Choose the paper, orientation and margins
astra create a5-memo.docx --template memo --page-size A5 --margins 18mm
astra create booklet.docx --template report --page-size 6x9in --margins left=0.8in,right=0.8in,gutter=0.25in
astra create slides.docx --template blank --page-size Letter --landscape
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--template` | `blank\|report\|memo\|…\|<file>` | Built-in template (default: `blank`; `astra create --help` lists them all) or a Word file `.docx`, `.dotx`, `.docm`, `.dotm` (see "A Word file as a template" below). New files carry a title, an author (`ASTRA_AUTHOR`, else `ASTra`) and created/modified times in `docProps`, plus settings, a font table and a theme, so Word opens them without a compatibility prompt. |
| `--page-size <paper\|WxH[unit]>` | `string` | Paper: Letter (default), Legal, Tabloid, Executive, Statement, Folio, A3, A4, A5, A6, B4, B5, B6, or a size such as `148x210mm` or `6x9in` (1 in to 22 in a side). The template is built for that page. |
| `--landscape` / `--portrait` | `flag` | Turn the page. A named paper is portrait unless you say landscape. |
| `--margins <length\|name=length,...>` | `string` | One length for all four margins (`20mm`, `0.75in`, `72pt`, or a number of twips), or pairs such as `top=20mm,left=25mm,header=10mm,gutter=8mm`. A page that cannot be laid out (text narrower than 0.75 in or lower than 0.5 in, a side outside 1 in to 22 in) is refused with the number that failed. |
| `--style-guide <name\|path>` | `string` | House style: bundled guide (`corporate\|default\|legal\|technical`) or path to a style-guide.md file. Skins `--from-md` tables (`headerFill`), `> [!TAG]` alerts (guide `defaultTheme`), charts, callouts, and code blocks where content omits styling. `--json` carries its summary plus guide-parse notes as `styleWarnings` (see §6). |
| `--allow-macros` / `--strip-macros` | `flag` | For a template file with macros (`.dotm`, `.docm`): keep them (the destination must end in `.docm`) or remove them (the result is a plain `.docx`). Without one, a file with macros is refused naming the parts. |
| `--force` | `flag` | Overwrite destination file if it already exists. |
| `--from-md <file>` | `string` | Populate newly created document from a Markdown file. |
| `--dollar-math` | `flag` | With `--from-md`, also read `$...$` as inline math (off by default because prices and shell text can look like math). `$$` blocks and `\(...\)` are always math. |

**A Markdown template.** `--template ./quarterly.md` takes a `.md` file that names what it is built on and holds the text, with variables:

```markdown
---
template: report
style-guide: corporate
title: Quarterly review {{quarter}}
quarter: Q1
client:
---

## Summary

Sales for {{client}} in {{quarter}}.
```

```bash
astra create q4.docx --template ./quarterly.md --var quarter=Q4 --var client="Acme"
```

`template:` is a built-in name or a Word file (default blank), `style-guide:` a guide name or `.md` file (`--style-guide` wins over it); every other name is a variable with its default, and also fills the cover field or placeholder of that name. `{{name}}` in the text takes the value of `--var name=value`, else the default; code blocks, code spans and formulas are left as written, and a value is written as text, not read as Markdown. A variable with no value becomes a placeholder `[name]`, which is listed and which `fill` fills later. When the base already has a placeholder of that name, such as the client of a report cover, the variable takes its label (`[Client or audience]`), so one `fill` reaches both. A name given with `--var` that nothing uses is reported. Files that the template names, and its images, are read from its own folder or from `--allowed-dir`. It brings its own Markdown, so `--from-md` is not given with it. `new_document` takes the same file with `variables`, and so do `Document.create` and Python `create(template=..., variables=...)`.

**A Word file as a template.** `--template company.dotx` (a value that ends in `.docx`, `.dotx`, `.docm` or `.dotm`, or holds a `/` or `\`) makes the new document from a Word file, for `create` and `import` alike. The file is only read: the document keeps its own styles, margins, headers, footers and colours (except where a `--style-guide` sets them), is retyped as a document (a `.dotx` is a template by its content type, and the result is not), and gets new dates and, when `ASTRA_AUTHOR` is set, that author (otherwise the author of the file stays). The destination cannot be the template file. Markdown from `--from-md` or `import` is appended after the content of the file and nothing is replaced (the result says `TEMPLATE_CUSTOM`); fill the placeholders of the file with `batch: replace` (`placeholdersRemaining` lists the ones that ASTra finds). `--page-size`, `--landscape` and `--margins` apply to every section of the file, and the result says so; without them the pages stay as the file has them. A guide acts on such a file only when `--style-guide` names one: without it the look of the file stays untouched. With one, the guide wins for every key it sets (fonts, sizes, colours, line spacing, paper, margins, header and footer), at creation, and the result names what changed (`The style guide changed these parts of the template: body text (font), Heading 1 (colour, font), page.`). A style of the file that has a font of its own, other than the body font, keeps it. Styles that use the main colour of the file (the colour of its Heading 1) take `Primary`; formatting written directly on the content stays. A value that is neither a file nor a built-in name is refused with the closest name (`reprot` gives `did you mean "report"`). Macros follow the rule for opening a document: a file with macros is refused naming the parts; `--strip-macros` removes them and writes a plain `.docx`; `--allow-macros` keeps them and the destination must end in `.docm` (exit 2 otherwise). A guide also works there: `styleGuide` of `new_document`, and `compose.styleGuide` of `Document.create`, whose `createWarnings` says what changed. In the MCP tool `new_document` and in the Python `create`, `template` takes the path of a Word file inside an allowed folder, with the same jail as `open_document`; these write `.docx` only, so they offer `stripMacros` (`strip_macros=True`) and no way to keep macros. The TypeScript `Document.create({ template: './company.dotx' })` takes `allowMacros` and `stripMacros` from its options.

**Numbers and cross-references (in Markdown):**

| Write | Meaning |
|---|---|
| `$$ E = mc^2 $$ {#eq:energy}` | A numbered equation with the label `energy`. `\tag{A.1}` inside the block gives the number yourself. |
| `![Caption text](chart.png){#fig:chart}` | A figure with a numbered caption. The label may also stand on the next line. |
| `Table: Caption text {#tab:results}` | A numbered caption for the table just before or after this line. |
| `## Model {#sec:model}` | A heading that can be cited. |
| `@eq:energy`, `[@eq:energy]` | The number, or the number in brackets. `@fig:`, `@tab:`, `@sec:`, `@fn:` (a footnote `[^name]`) and `@page:` (the page of any label) work the same way. |

References become Word fields, so Word can update them, and later batches renumber them when equations, figures or tables are added, moved or deleted. A reference to a label that does not exist is refused with its line. Write `\@` for a plain `@`. Markdown export writes a reference as the number or text it shows, and a numbered equation as its `$$` block with its label. In a batch, use the `field` operations `insertRef`, `setLabel` and `setNumbering`, and the `label` key of `equation`, `setCaption` and `footnote` (`astra help field`).

**Math & equation options:** With `--from-md`, `$...$` syntax is treated as inline math only when `--dollar-math` is specified (preventing prices or shell variables from misinterpreting as math). Display equations (`$$...$$`), standard LaTeX inline delimiters (`\(...\)`), and equation accents are always parsed and compiled into native Office Math (OMML), in paragraphs, lists, alerts and table cells. A `|` inside a formula in a Markdown table belongs to the formula and does not end the cell.


---

### 4.6 Markdown Import (`astra import`)

Converts a Markdown file into a `.docx` document.

```bash
astra import release_notes.md -o release_notes.docx --template blank
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `-o <out.docx>` | `string` | Destination file path. |
| `--template` | `<name\|file>` | Built-in template or Word file to compose onto, as for `create` (default: `blank`). |
| `--page-size`, `--landscape`, `--portrait`, `--margins` | | The page of the document, as for `create`. |
| `--force` | `flag` | Overwrite destination file if it exists. |
| `--allowed-dir <dir>` | `string` | One more folder for block images and charts, besides the folder of the Markdown file. |
| `--dollar-math` | `flag` | Also read `$...$` as inline math (off by default because prices and shell text can look like math). `$$` blocks and `\(...\)` are always math. |
| `--style-guide <name\|path>` | `string` | House style (bundled `corporate\|default\|legal\|technical` or guide `.md` path; a file that you name is read wherever it is). Same skinning as `create --from-md`. |

**Math & equation options:** `$...$` syntax is treated as inline math only when `--dollar-math` is specified. Display equations (`$$...$$`), standard LaTeX inline delimiters (`\(...\)`), and equation accents are always parsed and compiled into native Office Math (OMML), in paragraphs, lists, alerts and table cells. A `|` inside a formula in a Markdown table belongs to the formula and does not end the cell.

---

### 4.6.1 Adding Markdown to an existing document (`astra compose`)

`import` and `create --from-md` make a new file. `compose` adds Markdown to a file that exists, at a place you choose. It is the command-line side of the MCP tool `compose_document`: both call the same compose function.

```bash
astra compose report.docx new-section.md --anchor 550B88F0 --position after
cat notes.md | astra compose report.docx - --anchor start --position before --out report-v2.docx
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `<file.md\|->` | `string` | The Markdown to add, or `-` for stdin. |
| `--anchor <nodeId\|start\|end>` | `string` | Where the blocks go: a node id from `astra inspect`, `start` or `end`. Without it the blocks go after the last node. |
| `--position before\|after` | `string` | The side of the anchor the first block goes on (default `after`). Needs `--anchor`. |
| `--replace-body` | `flag` | Remove the sample body of a built-in template even when you edited it. Without it an untouched sample body is replaced, and an edited one is kept with the Markdown after it. The command line says `replaced the sample body` or `appended after the sample body`, and `--json` has `sampleBody`. Refused, with nothing written, when the document has no sample body and together with `--anchor`. In the tools and libraries it is `body: "replace"` (`body="replace"` in Python). |
| `--out <docx>` | `string` | Write the result to another file and leave the input as it is. Without it the file is edited in place. A file that is already there is kept unless `--force` is given. |
| `--force` | `flag` | Replace the file named by `--out` when it exists. |
| `--allowed-dir`, `--dollar-math`, `--style-guide` | | As for `import`. |
| `--strict`, `--no-history`, `--backup[=<path>]` | | As for `batch`. |

The result goes through the same validation gate as `batch`, and a compose that fails writes nothing. The reply lists the ids of the new nodes as `astra inspect` reports them for the saved file (`createdNodeIds` with `--json`). An in-place compose on a file with a history is recorded as one revision, so `astra revert` undoes it.

---

### 4.6.2 Agent skill (`astra skill`)

The skill is a short `SKILL.md` and eight topic files that teach a coding agent how to work with ASTra: read cheaply, edit with batches, review (tracked changes and comments), tables and charts, table of contents and page layout, style guides and units, a visual check, and history. It uses the MCP tools when the agent has them and this command line when it does not. The operation reference in it is made from the schema that checks operations, and CI runs every example in it against the built program, so it cannot name a command, flag, tool or operation that does not exist.

```bash
astra skill list
astra skill install --agent claude
astra skill install --agent claude,codex --scope project
astra skill install --dir ./my-agent/skills
astra skill print references/review.md
```

| Agent | User folder | Project folder |
|---|---|---|
| `claude` (Claude Code) | `~/.claude/skills` | `.claude/skills` |
| `codex` (OpenAI Codex) | `~/.agents/skills` | `.agents/skills` |
| `gemini` (Gemini CLI) | `~/.gemini/skills` | `.gemini/skills` |
| `opencode` | `~/.config/opencode/skills` | `.opencode/skills` |
| `antigravity` | `~/.gemini/config/skills` | `.agents/skills` |
| `cursor` (Cursor; also reads the `claude` and `codex` folders) | `~/.cursor/skills` | `.cursor/skills` |
| `vscode` (VS Code Copilot; also reads the `codex` folder) | `~/.copilot/skills` | `.github/skills` |

The folders are the ones that each agent's own documentation names. The skill goes into `<folder>/astra/`. Install again after an upgrade: the same version is left as it is, an older one is replaced, and a folder named `astra` that this command did not make is refused unless you pass `--force`. `--dir <folder>` copies the skill into any other skills folder.

---

### 4.6.3 MCP server in an assistant (`astra mcp add`)

`astra mcp` is the MCP server. `add`, `remove` and `list` put it into the settings of the AI assistants on the computer, so that nobody edits a settings file by hand.

```bash
astra mcp list                                   # every assistant, its settings file, and what is added there
astra mcp add claude                             # the Documents folder
astra mcp add cursor,vscode --allowed-dir ~/work/contracts
astra mcp add all --allowed-dir ~/Documents      # every assistant found on this computer
astra mcp remove all
```

| Name | Assistant | What is changed |
|---|---|---|
| `claude` | Claude Code | through `claude mcp add --scope user` |
| `codex` | OpenAI Codex | through `codex mcp add` |
| `gemini` | Gemini CLI | `~/.gemini/settings.json` |
| `antigravity` | Antigravity | `~/.gemini/config/mcp_config.json` |
| `opencode` | opencode | `~/.config/opencode/opencode.json` or `.jsonc`, under `mcp.servers` (opencode 2) |
| `cursor` | Cursor | `~/.cursor/mcp.json` |
| `vscode` | VS Code (Copilot) and Copilot CLI | `~/.copilot/mcp-config.json` (or in `$COPILOT_HOME`) |

Only the `astra` entry is written. The file is first copied to `<file>.astra-backup`, comments and other settings stay, and a file that is not valid JSON is left as it is. `--allowed-dir` (repeatable) names the folders the assistant may read and write through ASTra; without it that is your Documents folder (on Windows, the one Windows names, also when OneDrive has moved it). Restart the assistant afterwards.

---

### 4.6.3a Connect your assistants in one step (`astra setup`)

`astra setup` does the two things above for every assistant at once. In a terminal it lists the assistants it found, asks which to set up and which folders they may read and write (one at a time, Enter on an empty line to finish), installs the skill, adds the MCP server and ends with what `astra doctor` says. The install scripts of the program run it after installing.

```bash
astra setup                                                        # asks
astra setup --yes                                                  # every assistant found, the Documents folder
astra setup --assistants claude,cursor --allowed-dir ~/contracts   # asks nothing
astra setup --allowed-dir ~/Documents --allowed-dir ~/Desktop      # two folders: repeat the flag
astra setup --remove                                               # takes out what it put in
```

`--allowed-dir` names all the folders of the assistants you set up: it replaces the list they had, and without it they keep theirs. When the server refuses a path, it names the allowed folders, writing your home folder as `~` so that your account name does not go into the chat; `~/…` (on Windows `~\…` too) is read the same way in a tool call.

`--no-skill` and `--no-mcp` leave one half out. Where two assistants read the same skill folder, the skill is copied once. `--remove` takes out the skill folders that ASTra made, the `astra` entries that start this same program, and ASTra entries whose program is gone (after a Node.js upgrade, say). It names the entries it leaves.

If there is more than one copy of ASTra on the computer (the installed program and a global npm package, say), setup lists them and asks whether to remove the others. Nothing is removed without a yes. If you keep them, it does not ask again.

### Update (`astra update`)

```bash
astra update                  # lists the copies, asks, updates
astra update --check          # lists the copies and the newest version; changes nothing
astra update --yes            # no question (required without a terminal)
astra update --this-only      # only the copy that runs this command
astra update --version 0.6.0  # a named version, also an older one
astra update --notice off     # no notice about new versions
```

It updates every ASTra program in use: those on `PATH` and those that the settings of your assistants start. The installed program is updated by the install script of the new release, fetched over HTTPS from the releases; that script checks the program archive against `SHA256SUMS`. `ASTRA_DOWNLOAD_BASE` names another release address, which the command prints first and from which it reads releases only over HTTPS, from a `file://` folder of this computer, or over plain HTTP from this computer itself. A global npm package is updated by the npm that installed it, with its registry and proxy settings. Then the skill is refreshed; each assistant keeps its folders. Restart the assistants afterwards.

It does not touch packages that a project depends on (npm, pip) or Docker images: update those in their project. For an entry that runs a pinned version through `npx`, and for Homebrew or WinGet, it says what to run.

**Notice about new versions.** At most once a day, ASTra asks GitHub (installed program) or your npm registry (npm) for the newest version number. The request carries nothing about you or your documents. At a terminal you see one line a day. The MCP server adds one line to the first reply of a session, so that the assistant can tell you. There is no check with `--json`, in scripts without a terminal, under `CI`, in the HTTP server, in the worker or in the SDKs. `astra update --notice off` or `ASTRA_UPDATE_CHECK=off` turns it off.

---

### Update and uninstall, for each way of installing

| Installed with | Update | Uninstall |
|---|---|---|
| The install script, Linux and macOS | `astra update` | `curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh \| sh -s -- --uninstall` |
| The install script, Windows | `astra update` | `& ([scriptblock]::Create((irm https://github.com/Attentionform/astra/releases/latest/download/install.ps1))) -Uninstall` |
| `npm install -g` | `astra update` | `astra setup --remove`, then `npm uninstall -g @attentionform/astra` |
| `pip install attentionform-astra` | `pip install --upgrade attentionform-astra` | `pip uninstall attentionform-astra` |
| The engine package in a project | `npm install @attentionform/astra-engine@latest` in that project | `npm uninstall @attentionform/astra-engine` |
| The container image | build the image from the newer release archive and start a new container ([Server mode](server-mode.md)) | `docker rm` and `docker image rm` |
| Homebrew or WinGet | with that tool | `astra setup --remove`, then with that tool |

The install script takes out what `astra setup` put into your assistants before it removes the program. `npm` does not, so run `astra setup --remove` first; after `npm uninstall` there is no program left to do it. Your documents and their `.astra` history folders are never removed. Close your assistants before an update, or restart them after it: a server that is running keeps the old version until it starts again.

### 4.6.4 Edit session (`astra session`)

Each `astra batch` starts a process, reads the file and writes it. For an edit in many steps, `astra session` keeps the document open in a background process, as an MCP session does, and the steps talk to it.

```bash
astra session open report.docx                 # SESSION sess_...  revision=1 validation=valid
astra session call sess_... inspect_document '{"fidelity":"compact","limit":20}'
astra session batch sess_... ops.json          # an array of operations, or {"operations":[...]}
astra session batch sess_... -                 # operations on standard input
astra session save sess_... [--out edited.docx]
astra session close sess_...
astra session status
astra session stop [--force]
```

- Nothing is written to the file until `save`. `save` keeps the session open, so you can go on and save again.
- `call` runs any MCP tool by name with JSON parameters (`inspect_document`, `search_content`, `visual_inspect`, `get_document_history`, ...). It adds the `sessionId` when the tool takes one. The same checks and answers as the MCP server apply, and the answer is one line of JSON.
- The one-off commands do not use the daemon, and they are unchanged.
- **Where it runs.** The background process runs under your user. It listens on a socket in a folder that only you can enter (`$XDG_RUNTIME_DIR/astra-session` when that directory is private to you, else `astra-session-<uid>` in the temporary folder; Windows uses a named pipe), and it needs a token that only you can read. `ASTRA_SESSION_DIR` moves the folder. A folder that is a link, belongs to another user or can be entered by others is refused (`E_SANDBOX`). The folder of the document you open is allowed; `--allowed-dir <folder>` adds more. It keeps the environment variables of the command that started it (`OOXML_VALIDATOR_CLI`, `ASTRA_AUTHOR`, `ASTRA_OFFICE_VERSION`): run `session stop` and `session open` again to change them.
- **When it stops.** It stops by itself after 30 minutes with no open session and no command (`ASTRA_SESSION_IDLE_MS` changes this). It never stops by itself while a session is open. `session stop` is refused while sessions are open, because their unsaved edits would be lost; `--force` drops them.
- **If it crashes.** The open documents and their unsaved edits are lost. The next command answers `E_NOT_FOUND` and names `session open`. Save often.
- **Two commands at once.** Commands for one session run one after the other in the order they arrive; commands for different sessions run together.

---

### 4.7 Multi-Format Export (`astra export`)

Headlessly renders documents to PDF, HTML, or Markdown.

```bash
# Export to PDF (Word on Windows when installed, else LibreOffice in the system PATH; --renderer word|libreoffice names one)
astra export doc.docx --format pdf -o doc.pdf
astra export doc.docx --format pdf -o doc.pdf --renderer word

# Export to clean semantic HTML
astra export doc.docx --format html -o doc.html

# Export to GitHub Flavored Markdown
astra export doc.docx --format markdown -o doc.md
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--format` | `pdf\|html\|markdown\|md` | Output format. |
| `-o <outPath>` | `string` | Output file path (default: beside the input, with the extension of the format). |
| `--force` | `flag` | Replace an output file that exists. |
| `--view` | `final\|original` | HTML and Markdown: tracked changes accepted (default) or rejected. |
| `--image-mode` | `embed\|file` | Markdown: put pictures in the text as data URIs (default) or write them to a folder. |
| `--asset-prefix <dir>` | `string` | Markdown with `--image-mode file`: the image folder beside the output (default `media`). |
| `--untagged` | `flag` | PDF only: untagged output (default: tagged). |
| `--strict` | `flag` | PDF only: fail on a preflight blocker instead of warning. |
| `--require-verified-toc` | `flag` | PDF only: write nothing unless the page numbers of the table of contents are verified (or the document has none). See [Page numbers of a table of contents](#page-numbers-of-a-table-of-contents). |

**What HTML and Markdown keep:** colours only as hex values, links only to web, mail, telephone or relative addresses, and in Markdown a `<` that would open a tag as `&lt;`.

**Render failures:** LibreOffice has 30 seconds to make a PDF, all attempts together (a document with a table of contents is made up to three times, each with that limit; page images of `visual` and `inspect --visual` have 60). When it fails or does not finish, ASTra ends it with its helper processes, writes nothing and reports `E_RENDER`.

**Input validation:** PDF `export` (and other format exports) refuses invalid or corrupted input upfront with exit code 1 (`E_VALIDATION`). Validation occurs before invoking conversion pipelines.

**Known limits of export (intended behavior):** Markdown export is skin-blind: table shading, callout themes, code-block colors, and heading colors never survive (the format has no skin channel), and no record of the producing guide is kept, so re-import skin requires re-attaching the guide (`import --style-guide` / `create --from-md --style-guide`). Footnote markers hop over trailing punctuation (`[^1].` → `.[^1]`) and a blank line is injected between consecutive tables. HTML export uses fixed table/callout CSS (not the guide or the OOXML shading).

---

### 4.8 Text Search (`astra search`)

Searches the body, table cells, headers, footers, footnotes and endnotes (comments with `--scope all` or `comments`), and returns the matches with the stable ids that the other commands take as targets.

```bash
# Find every paragraph containing the text
astra search contract.docx "Indemnification" --limit 5

# Searching ignores upper and lower case
astra search contract.docx "Section 4.1" --json

# A regular expression, the next page of matches, and only under one heading
astra search contract.docx "Section \d+\.\d+" --regex --offset 20 --section Terms
```

Each paragraph or cell gives one match, at its first occurrence, with a preview centred on it and the headings above it. A table hit adds the address of the cell that holds the match, such as `t_3F2A9C1B RegionRevenueNorth120South98 [cell: t_3F2A9C1B:r3c1]` (`cell` in `--json`). Pass the address as the `target` of a `replace`, `style`, `namedStyle`, `clearFormat`, `hyperlink`, `bookmark` or `comment` operation. A header or footer hit has no node id: the line starts with the part and the stable id of the paragraph (`word/header1.xml#1A2B3C4D`; `paragraphId` in `--json`). That id is the same on every read and after a save and reload, and it is not repeated anywhere else in the document. A footnote or endnote hit, and a hit in a table inside a table, also adds `[paragraph: <id>]` (`paragraphId` in `--json`): pass that id to `replace`, `style`, `namedStyle` or `clearFormat`. Text that a tracked change deleted is left out unless `--include-deleted` is given; the match then says `deleted`, `inserted` or `changed`.

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--limit <n>` | `number` | Maximum number of matches to display (default: 20, at most 500). |
| `--offset <n>` | `number` | Skip this many matches, to reach the next page. The last line says how many there are in all and which `--offset` shows the next ones. |
| `--regex` | `flag` | Read the query as a JavaScript regular expression (at most 200 characters; stopped after about half a second). |
| `--case-sensitive` | `flag` | Upper and lower case differ. |
| `--section <heading>` | `string` | Only matches under a heading that contains this text. |
| `--scope <body\|comments\|all>` | `string` | What to search (default: everything except comments). |
| `--include-deleted` | `flag` | Include text that a tracked change deleted. |

---

### 4.9 Structure Normalization (`astra normalize`)

Normalizes and repairs XML namespace declarations, sorts element sequences into ISO/IEC 29500 order, and eliminates redundant styling runs. It then repairs known validator error kinds one rule at a time: element order in settings, styles, section properties, tables and runs; decimal values in integer attributes; on/off attribute values; smart tags; duplicate shape types and a few others.

Each repair is checked alone. A repair that changes the visible text or adds a validator error is dropped and listed under `rolledBack` in the `--json` output. `remaining` is the number of validator errors left (`-1` when the validator did not run). `normalize` does not claim the result is valid. `--dry-run` lists the allowlist rewrites only and does not run the repair rules.

With a history repository and an in-place write, `normalize` commits the state before the repairs (when it differs from the head) and then the result, so `astra revert <docx> --steps 1` returns the original. `--no-history` turns this off. Without a repository the `--backup` copy is the way back.

```bash
astra normalize legacy_doc.docx --out clean_doc.docx
```

A file that `--out` names and that already exists is kept unless `--force` is given.

---

### 4.10 Document Statistics (`astra stats`)

Calculates document telemetry including word count, paragraph count, and an estimated editorial page budget. Actual pagination depends on the rendering application, fonts, layout and document content; export a PDF when a physical page count is needed.

```bash
astra stats report.docx
```

```text
STATS report.docx: words=1420 paragraphs=48 tables=3 pages~5
```

---

### 4.11 Visual Page Rendering (`astra visual`)

Renders one saved-file page to PNG or JPEG with a headless renderer (Word on Windows when installed, else LibreOffice; same renderer as `inspect --visual`). See [Rendering programs](#rendering-programs-and-network-references).

```bash
# Render first page of saved document to PNG
astra visual report.docx --out preview.png

# Render specific page to JPEG with custom limits
astra visual report.docx --page 2 -o preview_p2.jpg --format jpeg --force
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--page <n>` | `number` | 1-based page number to render (default: `1`). |
| `--out <path>`, `-o` | `string` | Destination image file path (required). Refuses to overwrite existing file without `--force` (exit code 2). |
| `--format` | `png\|jpeg` | Image format (default: `png`). |
| `--force` | `flag` | Overwrite destination file if it already exists. |
| `--allow-macros` | `flag` | Allow document macros during headless conversion. |
| `--strip-macros` | `flag` | Strip document macros before rendering. |
| `--max-ratio <n>` | `number` | Zip-bomb compression ratio limit (default: `100`). |
| `--max-uncompressed-bytes <n>` | `number` | Zip-bomb uncompressed size ceiling (default: `209715200`). |
| `--dpi <72-300>` | `number` | Pixels per inch of the image (default: the renderer's own). Same as `dpi` of the MCP tool `visual_inspect`. |
| `--jpeg-quality <1-100>` | `number` | Quality of a `jpeg` image (default: the renderer's own). Same as `jpegQuality` of `visual_inspect`. |
| `--renderer <auto\|word\|libreoffice>` | `string` | DOCX-to-PDF program (default `auto`: Word on Windows when it is installed, else LibreOffice, and LibreOffice again if Word fails; LibreOffice on Linux and macOS). `word` is Windows only and never falls back. Env `ASTRA_RENDERER`. |
| `--pdf-to-image <auto\|windows\|poppler>` | `string` | PDF-to-image program (default `auto`: on Windows the built-in renderer first, then Poppler; elsewhere Poppler). Env `ASTRA_PDF_TO_IMAGE`. |
| `--allow-network-references` | `flag` | Let the renderer load content from network locations the document names. Default: not loaded. Env `ASTRA_ALLOW_NETWORK_REFERENCES=1`. `--no-allow-network-references` overrides the variable. |
| `--show-markup` | `flag` | Draw tracked changes and comments (default: Word draws content only, LibreOffice draws tracked changes but no comments). Env `ASTRA_SHOW_MARKUP=1`. `--no-show-markup` overrides the variable. See [Tracked changes and comments in renders](#tracked-changes-and-comments-in-renders). |

`visual` renders the saved on-disk document file. For MCP sessions where unsaved edits exist in memory, call `save_document` first or use `visual_inspect`. A missing renderer or page-image program stops `visual` with exit code 1 (`E_DEPENDENCY`) and a remedy; `inspect --visual` degrades instead and keeps exit code 0.

#### Rendering programs and network references

Two programs sit between a document and a page image. Each has its own switch.

| Step | Switch | Choices | Default |
|---|---|---|---|
| DOCX to PDF | `--renderer`, env `ASTRA_RENDERER`, MCP `renderer` | `auto`, `libreoffice`, `word` | `auto`: on Windows Word if installed, else LibreOffice, with LibreOffice as the fallback when Word fails; LibreOffice on Linux and macOS |
| PDF to image | `--pdf-to-image`, env `ASTRA_PDF_TO_IMAGE`, MCP `pdfToImage` | `auto`, `windows`, `poppler` | `auto`: Windows built-in renderer, then Poppler; elsewhere Poppler |

- A value on the command line (or in the MCP call) beats the environment variable.
- A named program never falls back. `--renderer word` on a machine without Word stops with `E_DEPENDENCY` and names the fix.
- `auto` for the page-image step falls back from the Windows renderer to Poppler when the Windows renderer cannot draw a page. The result says so: `rasterizer.fallbackFrom` and `rasterizer.fallbackReason` in `--json`, and a `note:` line on stderr.
- `word` needs Microsoft Word 2010 or later on Windows. ASTra starts its own hidden Word process through PowerShell, opens a copy read-only, saves a PDF and closes Word with `Quit()`. It never ends Word by force, so a Word that hangs on a document stays until you end it. Windows cannot prove that a Word reached through COM is not shared with another automation client, so before it changes anything ASTra checks that the instance is its own and refuses when the instance looks used or older than the call (nothing is changed or closed; under `auto` ASTra then uses LibreOffice). A client that attaches in the moment between those checks and `Quit()` could still lose its Word. This risk applies to every Windows machine with Word now that `auto` prefers it; `--renderer libreoffice` (or `ASTRA_RENDERER=libreoffice`) avoids it. Documents that are password-protected are refused (`E_VALIDATION`) before Word starts. Under `auto` on Windows, ASTra tries Word first when it is installed and falls back to LibreOffice when Word fails (for example Word could not start, the review view could not be set up, or the launch lock was busy). The result says so: `renderer.fallbackFrom` and `renderer.fallbackReason` in `--json`, and a `note:` line on stderr. A Word that fails because of the machine (it cannot start or hangs) is skipped for a while, so later `auto` renders do not wait on it. If neither program is available, the render stops with `E_DEPENDENCY`.
- The Windows page-image renderer is built into Windows 10 and later and needs no install. It draws the PDF crop box, where Poppler draws the media box, so a PDF with a crop box differs by that margin. Word and LibreOffice lay a page out differently, so page breaks can differ between `--renderer word` and `--renderer libreoffice`.
- WSL is a Linux process: it always uses LibreOffice and Poppler, even when Windows has Word.

Network references. A document can name content at a network location: a linked image, an attached template, a field such as `INCLUDETEXT`, `INCLUDEPICTURE` or `LINK`, a linked sub-document or a mail-merge source. A renderer that loads it contacts that location, and for a Windows file share (`\\host\share`) the machine can send the user's Windows login hash. ASTra therefore changes these references on the copy it renders and leaves the original file alone. By default no network location is contacted. `--allow-network-references` (env `ASTRA_ALLOW_NETWORK_REFERENCES=1`) turns that off. Over MCP, `allowNetworkReferences: true` also needs that variable in the server settings. Use it only when you have asked for content from those locations to appear in the render. The `--json` result reports what was changed in `references`: a count, and up to 50 entries that name the package part, the relationship id or field number, the kind and the type. No host name and no path from the document appears in the report. References to files of your computer are always changed, with or without the flag, and a document whose references cannot be checked is not drawn (`E_SECURITY`).

### Page numbers of a table of contents

LibreOffice prints the numbers a table of contents holds and does not recalculate them, and ASTra writes estimates. So when a PDF export or a page preview uses LibreOffice and the document has a table of contents, ASTra fills the numbers from LibreOffice's own layout in the temporary copy that is drawn, draws it again, and compares: at most three draws in all. A document without a table of contents is drawn once. The file you have is never changed.

The numbers are the ones printed on the page, so roman front matter, a restart at 1 and lettered appendix pages come out as they are in the footer. The `--json` result, the MCP result (`toc`) and the library result say how far to trust them:

| `toc.status` | Meaning |
|---|---|
| `verified` | Every entry's number is the page of its heading in the output. |
| `unverified` | The pages kept moving, the layout could not be read, or an entry has no heading ASTra can find (a typed entry, a table of figures without links). `reason` and `entries` say which. The output is written, and the command line prints a warning that names the entries. |
| `not-checked` | Word drew the file, and Word calculates its own fields. |
| `none` | The document has no table of contents. |

`--require-verified-toc` (MCP `requireVerifiedToc`) lets only `verified` and `none` pass: otherwise nothing is written, the command exits 1 and says what to do (for `not-checked`: use `--renderer libreoffice`). A second draw costs about as long as the first, so a document with a table of contents takes two or three draws.

### Tracked changes and comments in renders

By default a render shows the document without review marks, and what that means depends on the program. Word draws the content only: tracked changes appear as if accepted and comments are not drawn. LibreOffice draws tracked changes with their marks even with the switch off and draws no comments. Neither program draws a comment in the default render.

`--show-markup` (env `ASTRA_SHOW_MARKUP=1`, MCP `showMarkup`) asks for the review view:

- **Word (Windows).** ASTra exports with markup (Word's "Export with markup"): tracked changes appear inline and comments in balloons. ASTra sets the review view it needs on its own hidden Word, restores the settings it changed before it closes the document, and reports `markup.warnings` for a setting Word would not take. If the view cannot be set up, the render fails with `E_RENDER`. Under `auto` ASTra then falls back to LibreOffice and draws the comments in the margin; a named renderer (`--renderer word`) never falls back.
- **LibreOffice.** ASTra asks for comments in the margin. LibreOffice ignores an export option it does not know, so ASTra reads the program's version first. A version below 7.6.7 fails with `E_DEPENDENCY` ("has not been tested"), and a version that cannot be read fails the same way ("could not determine"). 7.6.7 is the oldest version checked, not a promise about every later one; see [Page layout, known limits](page-layout.md#9-known-limits).
- **Layout changes.** The review view uses a different layout mode. Pages can be scaled and pagination can change, so page numbers in a markup render can differ from a render without markup.
- **A very long comment can be cut short in both programs.** LibreOffice: every version that was tested cut a long comment short in the margin, either at the page edge or at the end of the box when other comments follow close below. Word: a balloon has a maximum height and ends with an ellipsis; a 60-word comment with two comments below it was complete, a 300-word one ended after about 150 words (Word 16.0.14334.20974). Every markup render carries a warning for the program that drew it.
- **Privacy.** The output shows author names, deleted text and comments. Check it before sharing it. The command line prints this on stderr and the MCP tools return it in `notes`.

The `--json` result has `markup`: `requested`, `renderer` (`word` or `libreoffice`), `mode` (`export-with-markup` or `comments-in-margin`) and `warnings`. It records what was asked and which mode the renderer was told to use. It does not check the image. `export` takes `--show-markup` for PDF only.

---

### 4.12 Document History (`astra history`)

Inspects recorded sidecar version control commits for a document, listing revisions from newest to oldest.

**Where history lives.** By default ASTra keeps each document's history in a hidden folder next to it, `<docDir>/.astra/<file>/`; `astra history <docx> --where` prints the folder. Everything ASTra keeps beside your documents is inside `.astra/`: the histories, the list of the documents that have had one (`.astra/.astra-tombstones.json`, so that a deleted history is noticed instead of silently starting a new one), and a `.gitignore` that holds `*`, so a git repository around your documents ignores all of it. ASTra never uploads any of it. Removing the whole `.astra/` folder removes the list too, so it is not noticed.

To keep history somewhere else, set `ASTRA_HISTORY_DIR` to a directory (for the CLI and for the MCP server's environment). Each document's history then lives in `$ASTRA_HISTORY_DIR/<key>/<file>/`, where `<key>` is a short hash of the document's folder, so two folders holding a file of the same name keep separate histories, and the tombstone registry sits in `$ASTRA_HISTORY_DIR/<key>/`. Nothing is written beside the document. History made under one setting is not visible under the other: set it before the first save, and keep it set.

To permanently discard a document's history and captured original, first close all ASTra sessions using it. Delete that document's history folder shown above, then edit `.astra-tombstones.json` in `.astra/` (or in `$ASTRA_HISTORY_DIR/<key>/`) and remove only the JSON property whose key is that document's file name. Preserve entries for other documents. This cannot be undone without a backup. The next MCP open, or CLI `history --init`, creates a fresh history from the file as it exists then. If the tombstone is left behind, ASTra warns that the old history disappeared.

```bash
# View commit history (read-only)
astra history report.docx

# Initialize history tracking baseline on an untracked document
astra history report.docx --init

# Another program changed the file: add it to the history before you revert or redo
astra history report.docx --record

# List a window of the commits (the reply gives nextOffset when more follow)
astra history report.docx --limit 10 --offset 10
```

```text
ORIGINAL available, sha256 da9bcb1c...
HISTORY report.docx: 2 commits, head 2f2f8b6
  2f2f8b6 2026-12-24T13:47:48.000Z ASTra Agent: batch: 1 operation(s) (insert)
  0e4a47a 2026-12-24T13:47:47.000Z ASTra: Initial state
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--init`, `--track` | `flag` | Initializes a sidecar history repository with the current file state as baseline if no sidecar exists yet. |
| `--record` | `flag` | Add the file as it is now to its history, after another program changed it. |
| `--where` | `flag` | Print the folder that holds the history, and nothing else. |
| `--export-original <out>` | `string` | Write the captured original bytes to a new file. |
| `--restore-original` | `flag` | Put the captured original bytes back in place. |
| `--force` | `flag` | With `--export-original`: replace an existing file. |
| `--limit <n>`, `--offset <n>` | `number` | List a window of the commits (limit 1 to 100; default: all). |

History commands strictly refuse a history repository whose `.git` entry is a redirect file with error code `E_IO`.

---

#### Exact original-file recovery

Opt into history **before your first edit** to capture the current DOCX bytes:

```bash
astra history report.docx --init
astra history report.docx --export-original untouched.docx
astra history report.docx --restore-original
```

The listing and `--init` report `original.available`, its SHA-256 and size, or an explicit reason it is unavailable. Export returns the captured bytes without changing the working file or recording a commit. Existing destinations are refused unless `--force` is supplied. Restore replaces the working file with those exact bytes and records a new history commit. If restore succeeds with `durabilityUnconfirmed: true` in JSON, the exact bytes were replaced but the filesystem did not confirm that the directory update was durably synced. It refuses unrecorded changes even with `--force`; close other programs editing the file before restoring. Ordinary revert and redo recover document states and can reserialize the ZIP, so only direct original export and restore promise exact source bytes. The next normal save also normalizes the document as usual.

CLI capture occurs only at explicit `history --init`. Older history stores have no captured original and are not migrated. A failed or corrupt capture never returns a substitute. The retained original counts toward the history storage quota. **Sanitize cleans the working file only; the original and earlier history can retain names, deleted text and other sensitive data.** The sidecar must be retained to recover the original.

#### What the original-recovery guarantee covers

When a document first receives a history, ASTra reads its bytes from disk before parsing them, stores them next to the history, and records their SHA-256. `--export-original` and `--restore-original` return exactly those bytes, and only after reading them back and checking the hash. The guarantee holds when all of these are true:

- the history was created with original capture (older histories without an original are not migrated);
- the history folder is still there, together with `.git/astra-original/original.snapshot` inside it;
- one ASTra process at a time works on the document (see "One writer per document" below).

The original is the file at that path when its history is created. If a save writes to a different path that already holds a document with no history (Save As onto an existing file), the bytes that were overwritten become the retained original of the new history, and a later restore returns them. `--restore-original --allow-macros` is needed when the original carries macro parts, as for any command that opens such a file; export never opens the file and needs no flag.

If any check fails, ASTra reports why (`original.reason`, for example `no-history`, `predates-feature`, `capture-failed`, `incomplete` or `initializing`) and never substitutes another file. The stored original is a plain copy of the input, so it can hold text, names and metadata that you later removed from the working document; sanitizing the working file does not change it. It also counts toward the history quota. Where the filesystem cannot confirm that a directory update reached storage, restore reports `durabilityUnconfirmed`. ASTra does not test power-loss durability. Storing and exporting an original uses a hard link to publish the finished file exactly once, so a location whose filesystem does not support hard links (some network shares and FAT or exFAT volumes) cannot hold an original; capture then fails with an explicit reason, or export asks for another directory. A history folder copied with a tool that skips hidden folders loses the original.

#### One writer per document

ASTra coordinates only the creation of a history, and checks a session file's SHA-256 fingerprint before writing (`E_CONFLICT` if changed outside the session), without holding an OS file lock. Give each document to one writer at a time, or give each writer its own copy. Merging edits from two agents is not supported.

Do not run older ASTra versions that do not participate in the history-creation lock on the same document at the same time.

#### Interrupted captures and a stuck initialization lock

ASTra removes its own temporary file after a handled success or failure. A crash during capture can leave a file named `.original.snapshot.astra-tmp-<uuid>` in the history's `.git/astra-original/` folder (by default `<docDir>/.astra/<file>/.git/astra-original/`; with `ASTRA_HISTORY_DIR`, the matching folder under that root). It counts toward the quota and can hold sensitive document bytes. After stopping every ASTra process that uses that history, delete only that temporary file by hand. No command removes it for you. Never delete `original.snapshot` itself: it is the retained original.

First history creation takes an exclusive `.astra-init.lock` file in the history folder. If a process is killed before it can release the lock, the MCP save, revert, redo and restore tools and the CLI `batch`, `normalize`, `revert`, `redo` and `history --restore-original` commands (when they would record history) refuse before they touch the file, with an error that names the lock and, when it can, the process that created it (process id and host name). A process that is not found on this host does not prove the lock is stale, because the lock may belong to a process on another machine that shares the folder. ASTra never removes the lock and never waits for it. To clear it:

1. Make sure no ASTra process (agent, pipeline or CLI run) is using the document, on any machine that can reach the folder.
2. Copy the history folder aside as a backup.
3. Delete `.astra-init.lock`.
4. If the history has no commits, run `astra history <file> --init`. If an `original.snapshot` is already there and its SHA-256 differs from the file you are initializing, `--init` refuses and keeps both; `astra history <file> --export-original <out>` still writes the retained bytes, so the earlier document is not lost.

ASTra does not promise cross-process locking on network filesystems.

### 4.13 Preview Revert (`astra preview-revert`)

Previews restoring package state `--steps <n>` commits back read-only without modifying the file on disk.

```bash
# Preview rolling back 1 commit
astra preview-revert report.docx --steps 1
```

```text
PREVIEW-REVERT report.docx: steps=1 -> 0e4a47a "Initial state" (ASTra; 2 recorded commits)
  affected package files (1): word/document.xml
  working file: clean at head 2f2f8b6 — a real revert would proceed
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--steps <n>` | `number` | Number of commits to roll back (default: `1`). |

---

### 4.14 Revert to Recorded State (`astra revert`)

Restores the package state `--steps <n>` commits back and records the restoration as a new append-only commit. Every package part is restored, including comment metadata, document properties and custom XML; a part the target commit does not have is removed. Commits recorded by older versions that hold fewer parts print a warning when restored (and `snapshotComplete: false` with `--json`), and the parts they never recorded keep their current content.

```bash
# Revert document state by 1 commit
astra revert report.docx --steps 1
```

**Options:**
| Flag | Type | Description |
|---|---|---|
| `--steps <n>` | `number` | Number of commits to roll back (default: `1`). |

---

### 4.15 Redo Reverted State (`astra redo`)

Re-applies the package state that was replaced by the most recent revert operation (one redo per revert head).

```bash
# Redo the last reverted state
astra redo report.docx
```

---

## 5. CI/CD & Scripting Recipes

### GitHub Actions: validate every `.docx` in a repository
This job fails if any `.docx` file under `docs/` does not meet the ECMA-376 schema (`validate` checks one file per call, so the job loops over them):

```yaml
name: Document Quality Gate
on: [push, pull_request]

jobs:
  validate-docs:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-node@v4
        with:
          node-version: 22
      - name: Validate every .docx under docs/
        run: find docs -name '*.docx' -print0 | xargs -0 -r -n1 npx -y @attentionform/astra validate
```

### Automated Document Templating Script
```bash
#!/usr/bin/env bash
# Create one report per client
for client in "Acme" "Stark" "Wayne"; do
  echo "Generating report for ${client}..."
  astra create "report_${client}.docx" --template report --force
  astra fill "report_${client}.docx" --set client="${client} Corp."
  astra export "report_${client}.docx" --format pdf -o "report_${client}.pdf" --force
done
```

---

## Check the machine (`astra doctor`)

```bash
astra doctor
```

Reading and editing need nothing but ASTra. Page images and PDF need LibreOffice with Poppler, or Microsoft Word on Windows. `doctor` checks the validator, those programs, the history folder and `astra.json`, and prints the command that installs what is missing. It also reports assistant entries whose program is gone, a skill from another version, and more than one copy of ASTra. It exits 1 only when something that ASTra needs is broken.

## Project defaults (`astra.json`)

Put an `astra.json` in a project folder to set its defaults once:

```json
{ "styleGuide": "./brand.md", "template": "report", "author": "Jane Doe", "pageSize": "A4" }
```

| Key | Default of |
|---|---|
| `styleGuide` | `--style-guide` |
| `template` | `--template` |
| `author` | `--author` |
| `pageSize` | `--page-size` |
| `orientation` | `--landscape` or `--portrait` |
| `margins` | `--margins` |

The nearest `astra.json` at or above the working folder applies. The one in your home folder is not read, and neither is a file that another user owns. A flag always wins, and each command that takes a value from the file says which. Files that it names are read from its own folder only, and there is no key that allows more folders. The page keys apply to built-in templates; a Word file as template keeps its own page. Only the command line reads it: the MCP server, the HTTP server and the libraries do not.

`astra config show` prints what applies where you are.

## 6. Style Guides (house skin)

To see the built-in templates before using one:

```bash
astra template list                                   # each template, one sentence, and what there is to fill
astra template preview report --out report.png        # its first page
astra template preview blank --style-guide legal --out legal.png   # a page of sample content in the look of a guide
astra template recipe memo --page-size A4             # the operations that draw it, for your page and guide
```

`recipe` prints the operations of a template as `astra batch` takes them (`astra template recipe memo > memo.json`, then `astra create out.docx --template blank --page-size A4` and `astra batch out.docx memo.json`). The result is the same document that `create --template memo` makes. Change an operation, drop one or add your own to make a template of your own. The recipe depends on the page and the guide, so give the flags that you will create the document with. Templates without a recipe are refused with the names of those that have one.

`preview` needs LibreOffice or Word. The library has the same as `listTemplates()`, `previewTemplate()` and `recipeOf()`, and Python has `list_templates()` and `template_recipe()`.

```bash
astra guide list                 # the guides that come with ASTra
astra guide show corporate       # every key, what the guide sets, and what the key changes
astra guide init brand.md        # a guide to start from, with every key in it
astra create report.docx --template report --style-guide ./brand.md
```

In `guide init`, a key in a comment is off and the document keeps the look of its template; take the comment marks away to turn it on. `guide show` also takes the path of your own guide and lists what could not be read in it. The same facts come from `listStyleGuides()` and `describeStyleGuide()` in the library, and `list_style_guides()` and `describe_style_guide()` in Python.

A style guide (`style-guide.md`) skins tables, callouts, code blocks, and charts. Bundled refs: `corporate`, `default` (the built-in guide, used when none is given), `legal`, `technical`.

### Guide-file spec

```markdown
# Style Guide: <name>

## Palette
- Primary: #1E3A8A
- Secondary: #0284C7
- Accent: #D97706
- Neutral Dark: #1E293B
- Neutral Light: #F8FAFC
- Link: #1D4ED8
- Chart Palette: #1E3A8A, #0284C7, #10B981, #F59E0B   (CSV, 4+ colors; short lists pad with defaults)

## Typography
- Font Family: Calibri
- Code Font: Consolas
- Heading 1: #1E3A8A, bold
- Heading 2: #0284C7, bold
- Heading 3: #0284C7, 12pt
- Body Size: 11pt
- Line Spacing: 1.15

## Tables
- Header Fill: #1E3A8A
- Header Text: #FFFFFF
- Header Bold: true
- Alternating Fill: #F8FAFC
- Border Color: #CBD5E1
- Keep Together: true

## Callouts
- Default Theme: slate
- Warning Theme: amber   (optional per-tag override; any of Note/Tip/Important/Warning/Caution Theme; last wins; unknown values fall back to Default Theme)

## Code Blocks
- Background: #F1F5F9
- Border Color: #CBD5E1

## Header
- Left: Acme Ltd
- Right: {title}

## Footer
- Left: Confidential
- Right: Page {page} of {pages}

## Brand
- Logo: logo.png
- Logo In Header: true

## Layout
- Page Size: A4
- Margin: standard
- Prevent Orphan Headings: true
- Widow Control: true
```

Rules: sections are `##`-headed (`table`, `callout`, `code` spellings accepted); entries are `- Key: value` bullets. Colors are `#RRGGBB` (3-digit shorthand expands with a warning; malformed values take the built-in default with a warning). Theme enum: `indigo|emerald|amber|slate|rose`. Margin enum: `standard|narrow|wide`. `Version: 1` (unknown versions parse best-effort with a warning). The parser never throws: every assumption lands in the guide-parse notes.

Rendered today: `tables.headerFill/headerText/headerBold/keepTogether/borderColor`, `tables.alternatingFill` (shades the odd data rows of a table made by `insert type:table`, by Markdown compose or by `table setShading`), `typography.heading1/heading2/heading3` and `typography.title` (colour, size and weight, only what is named; written into the style when a heading or title of that level is inserted, so every one of the level follows the guide, and into a new document), `typography.headingFont` (else `fontFamily`, when the guide sets one) for those two heading styles, `callouts.defaultTheme` + per-tag `callouts.tagThemes`, `codeBlocks.*`, `typography.codeFont` (the font of fenced code blocks and inline code in composed Markdown; the code text keeps the body text colour), `palette.chartPalette`, `layout.preventOrphanHeadings`. An explicit `headerFill` or `zebraFill` on `insert type:table` wins over the guide. `Preferred Themes` was removed from the format: nothing read it. A guide that still has it gets a note and the line is ignored; use `Default Theme` and the per-tag themes.

**What a guide gives a new document.** `create`, `import` and the MCP `new_document` build the template with the look of the guide. The template keeps its structure (cover, sections, headers and footers); the guide gives the look, for the keys it sets:

| Guide key | What it changes |
| --- | --- |
| `Font Family` | The body font (the document default). Also the font of the title and of every heading, unless `Heading Font` is set, so a document uses one font. |
| `Heading Font` | The font of the title, the subtitle and every heading. A style that takes its fonts from the theme keeps the theme's East Asian font: a Latin font has no Japanese, Chinese or Korean letters. |
| `Body Size` | The size of body text in points (`11pt`). The heading and title sizes scale with it. |
| `Line Spacing` | The spacing of running text, as a multiple of single spacing (`1.15`). |
| `Title`, `Heading 1` to `Heading 3` | Colour, `bold` or `not bold`, and size (`#1E3A8A, bold, 16pt`); `Title` also a font name. Only what you name changes, and it wins over `Primary`, `Secondary`, `Heading Font` and the scale. |
| `Link` (in `Palette`) | The colour of links. Without it links take `Primary`. |
| `Code Font` | The font of the code styles (`Code`, `Code Char`). |
| `Widow Control` | `true` keeps widow and orphan control on (the default); `false` turns it off in every paragraph. |
| `Primary` | The accent of the template: the cover rule, the title, Heading 1, links (also the links that compose and `insert` write) and the rule under a table header. Also the fill of a composed table header unless `Header Fill` is set, and the colour of Heading 1 in a document that already exists unless `Heading 1` is set. |
| `Secondary` | Heading 2. |
| `Neutral Dark` | The body text. |
| `Neutral Light` | The fill of code and of banded table rows (also the banded fill of composed tables unless `Alternating Fill` is set). |
| `Accent` | The `Callout` style of the template: its edge and its soft fill. Without it the callout follows `Primary`. Alerts composed from Markdown (`> [!NOTE]`) take the colours of `Default Theme` and the per-tag themes. |
| `Left`, `Center`, `Right` (under `## Header` or `## Footer`) | The header or footer of the pages after a first page or cover. A section that is there writes the whole header or footer, so add `{page}` to keep page numbers. The tokens `{title}`, `{page}`, `{pages}` and `{date}` (the date the document was made) become live fields. |
| `Logo` (under `## Brand`) | An image file in the same folder as the guide (png, jpg, gif, webp, bmp, tiff or svg): it replaces the sample logo in the logo place of a new template (the cover of report and proposal, the letterhead of letter and memo, the top of invoice). The place keeps its name `logo`, so `fill` can replace the picture later. A name that leaves the folder, or a file that is not a picture, is not used, and the guide's notes say why. |
| `Logo In Header` (under `## Brand`) | `true` also puts the logo, small, at the left of the header of the pages (not on a cover that fills the paper). On a template whose first page already shows the logo, such as letter, memo and invoice, it is shown there too. |
| `Page Size` | The paper of a new document, such as `A4` or `Letter`. A `--page-size` (or `page.size`) you give wins over the guide. |
| `Margin` | The page margin on every side: `standard` (the template's own), `narrow` (0.5 in), `wide` (1 in above and below, 2 in at the sides) or a length from 0.25 to 3 inches such as `0.75in` or `2cm`. A `--margins` (or `page.margins`) you give wins over the guide. |

A colour that cannot be read on white (`Primary`, `Secondary`, `Neutral Dark`) is darkened to a contrast of 4.5:1 and the result carries a note such as `Primary #FFD700 has a contrast of 1.4:1 on white, below 4.5:1; the title, headings and links use #8F7900 (4.5:1)`. A `Neutral Light` that is too dark for the text keeps the template's colour, with a note. A table header text that does not read on the header fill is replaced by dark text, or white, and the guide says so when it is read: `Header Text #FFFFFF has a contrast of 1.0:1 on Header Fill #FFFF99, below 4.5:1; table headers use #000000 (20.0:1)`. The `guide-contrast` rule of the linter reports the colours of the guide again at save and validate, with the colours that it sets for Heading 1 and Heading 2.

A key that the guide leaves out keeps the look of the template, and the built-in `default` guide sets nothing, so `--style-guide default` gives the same document as no guide. Composing onto a document that already exists writes the heading look into its Heading 1 and Heading 2 styles and skins what it inserts, but does not restyle the rest of the document.

**Compose without a guide.** `create --from-md`, `import` and `compose_document` use the built-in `default` guide when you pass none: navy table header with bold white text, shaded alternate rows, a light code-block box. Alerts keep their per-tag colours (NOTE, TIP, IMPORTANT, WARNING, CAUTION). To get the older look (grey header, no header text colour, no stripes), pass `--style-guide legacy` (MCP: `styleGuide: "legacy"`, for that call only, not stored on the session). The built-in guide can also be named, as `default`, anywhere a guide name is accepted (`create`, `import`, `batch`, `validate`, MCP `new_document` and `compose_document`); naming it gives the same tables and code blocks, but alert callouts take its slate theme instead of their per-tag colours. `legacy` is read only by `create`, `import` and `compose_document`; `validate` and `batch` refuse it as an unknown guide.

**Placeholders left after composing.** `create --from-md`, `import` and `compose` print one `NOTE` line naming the placeholders the Markdown did not fill, such as the cover fields `[Date]` and `[Client or audience]`, and Word content controls that still show their placeholder text. With `--json` the result has `placeholdersRemaining`: `[{"text", "target", "part", "kind"}]`. Fill one with `batch` and `{"action":"replace","target":<target>,"find":<text>,"text":"..."}`. The targets are read from the written file, so they work on it directly.

**What a template keeps when you compose onto it.** Markdown replaces the untouched placeholder body of a template, and the template keeps what its design needs. The `novel` template keeps its first chapter heading ("Chapter One", on its own page) when the Markdown does not begin with a `#` or `##` heading of its own, and composed paragraphs take the manuscript body style (first-line indent, double spacing). The `proposal` template keeps its Acceptance heading above the signature block. In `research-paper`, composed Heading 1 and Heading 2 are numbered (1, 1.1) like the sections of the template. Other templates keep composed paragraphs in the Normal style and headings unnumbered.

**The Contents page of a template.** The `report` and `proposal` templates have a Contents page that lists their headings, with estimated page numbers. When Markdown is composed onto them, the contents are built again from the headings of the body in the same step, each entry linked to its heading. A body with no heading leaves a field that says how to build it (right-click, Update Field). Word asks to update the fields when it opens the file, which corrects the page numbers; ASTra's LibreOffice renders correct them too. After you change headings by other operations, the contents are out of date until Word updates the fields.

**Table columns in composed Markdown.** A new table takes equal columns when they hold every word. When they would cut a word, as in a narrow section such as a newsletter column, the columns follow the content: the header words are kept whole first, then the words of the body as far as the width allows, and the cell margins at the sides are smaller in a narrow section. When the longest words still do not fit side by side, the text of that table is made only as much smaller as needed, down to 8 pt, and the result says so; a table with `widths` of its own keeps its text size. The alignment marks of the separator row are kept: `:---:` centres a column and `---:` right-aligns it, header included. A column with no mark is right-aligned when every filled cell is a formatted amount: currency (`$12,400`, `€1.234,50`, `12 000 kr`), a percentage (`+21.4%`) or a number with thousands separators or decimals (`1,200`, `3.14`). An empty cell or a dash does not count against it. Bare whole numbers (years, order numbers, ZIP codes) stay as written; write `---:` to align them.

**Lists, headings and tags.** Lists nest up to the nine levels of Word, and a numbered list starts at the number it is written with, so two lists do not count on from one another. A task item (`- [ ]`, `- [x]`) becomes a paragraph with a Word check box. A further paragraph or code block of a list item sits under it. Headings go to `######` (Heading 6). The tags `<br>`, `<sub>`, `<sup>` and `<u>` are read; any other HTML is refused with its line number. A table, quote or other block inside a list item is refused too.

**Front matter fills the cover.** `name: value` lines between two `---` lines at the top of the Markdown go into the placeholders of the document:

```markdown
---
title: Q3 Review
subtitle: Operations and finance
client: Board of directors
author: Finance team
date: 11 December 2026
---
```

The names are `title`, `subtitle`, `client`, `author`, `date`, or any placeholder name that `astra fill <file>` lists. `client` is also the recipient of a letter or memo (`recipient` works too), and `author` is the sender, your name or your business name, whichever the template has. A value goes into every place of that name, except `date`, which fills only the first (the signature date of a letter or proposal stays). `title` and `author` also set the file's properties. A name that no placeholder answers to is reported as a warning, and a placeholder with no value stays and is listed. With a `title` in the front matter, a leading `#` stays a heading and heading levels stay as written. Front matter with no Markdown after it fills the fields and leaves the sample body for a later compose.

**Title and notes in composed Markdown.** On a template with a title (report, proposal, technical-spec, research-paper and others), a leading plain `#` heading fills the title, and the other headings move up one level: `##` gives Heading 1, `###` Heading 2 and `####` Heading 3, so the body keeps a Heading 1 for the table of contents. On the blank document, and without a leading `#`, the levels stay as written. An italic-only line directly under the opening `#` title is the subtitle: it goes into the template's `subtitle` place (report, proposal, technical-spec), or becomes a paragraph in the *Subtitle* style under the title where the template has none, and in a document that is not a template. The style is already italic, so the emphasis is dropped. A `subtitle` in the front matter wins and leaves the italic line where it is. Only the line directly under the opening `#` title is read this way; for italic body text there, put another paragraph first or add plain text to the line. Italic lines anywhere else stay italic body text. A paragraph that starts with `[!NOTE]` (or TIP, IMPORTANT, WARNING, CAUTION) outside a blockquote stays plain text and compose reports a warning (CLI `composeWarnings`, MCP `warnings`); write each line with a `> ` prefix to get a callout.

### Precedence (explicit > guide > built-in)

| Content | Explicit | Guide | Built-in (no guide) |
|---|---|---|---|
| Batch/table op colors | op param wins | fills omitted params (dark fills gain guide header text by computed contrast) | legacy defaults |
| Compose Markdown tables | n/a (Markdown has no table styling) | `tables.headerFill` | `D9D9D9` gray |
| Batch callout `theme` | op `theme` wins | `callouts.defaultTheme` | `indigo` |
| Compose `> [!NOTE]`/`[!TIP]`/`[!IMPORTANT]`/`[!WARNING]`/`[!CAUTION]` | n/a (alert tags carry no theme syntax; every tag is generic) | `callouts.tagThemes[tag] ?? defaultTheme` | legacy per-tag map (NOTE indigo, TIP emerald, IMPORTANT slate, WARNING amber, CAUTION rose) |
| Code blocks / charts | explicit colors win | guide background/border; palette fills uncolored series in order | legacy grays / default palette |

A `> [!TAG]` alert composes to a callout and keeps bold, italic, code and links in its title and body. Any other `> quote` composes to paragraphs in the `Quote` style (left rule, italic, indented): a blank `>` line starts a new paragraph, `> >` nests up to three levels (a deeper level is written at level 3 with a warning), and flat lists and fenced code stay inside the quote. A table, heading or image inside a quote fails with a line number, because Word has no quote indent for them.

### Diagnostics contract (`styleWarnings` vs stderr)

Guide-parse notes (bad hex, unknown theme/version, duplicate keys, unknown keys) ride BOTH channels: human `WARNING:`/`STYLE-NOTE` stderr (or stdout `STYLE` lines for validate) AND machine JSON: `styleWarnings` on `create`/`import`/`compose`/`batch`/`validate` (`{ nodeId, rule, message }`, a note on the guide having the rule `guide-parse`; present only when non-empty, except that `validate` with a guide always has it), and the client-visible `warnings` array on MCP `execute_batch` (plus `styleGuideWarnings` on `new_document`/`compose_document`). Findings in the document (`table-header-contrast`, `chart-duplicate-colors`, `table-orphan`) are in the same list, in every way of writing: these commands with `--style-guide` (also as `STYLE` lines), `save_document`, and `Document.save` of the SDKs. Programmatic consumers never need to scrape stderr.

A guide that leaves a section out is normal, so it prints nothing. The sections that took the built-in defaults are listed in the JSON only: `styleDefaultsUsed` on `create`, `import` and `compose`, and `styleGuideDefaultsUsed` on MCP `new_document` and `compose_document`.

### Files and folders

On the command line, a file that you name in a flag is read wherever it is: `--style-guide`, `--template` and `--from-md`, and the Markdown file of `import` and `compose`. Naming it is your consent. The images and charts that a Markdown file references are read from the folder of that file and from `--allowed-dir`; a reference outside both is refused and nothing is written. Markdown from standard input (`compose <docx> -`) has no folder of its own, so it needs `--allowed-dir`. A relative guide name that is not in the working folder is looked for in `--allowed-dir`. Images that a `batch` operation names (`filePath`) are read from `--allowed-dir`, else from the folder of the input document.

The MCP server, the HTTP server and the agent toolkits are for a program, not a person at a keyboard, so they keep their folders: everything they read or write is inside the folders they were started with, and a guide file for a session is read from the folder of its document unless a folder is given.

Remote URLs are always refused, and an unknown guide name fails naming the available ones.

### Session semantics (MCP)

`new_document` attaches (persists for the session); `compose_document` with a guide **replaces** the session guide (not a one-shot); `execute_batch` with a guide overrides **that batch only**. Guides cannot be detached; open a new session; an empty `styleGuide` fails with `E_VALIDATION` saying so. Guided re-import after Markdown export: `import --style-guide` (export strips all skin; see §4.7).
