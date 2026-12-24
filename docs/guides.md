# Task guides

Short, runnable recipes for common Word document jobs. Every terminal example that edits turns on history first (`astra history <file> --init`).

- [Review a contract](#1-review-a-contract)
- [Write a report](#2-write-a-report)
- [Templates, brand, and fill](#3-templates-brand-and-fill)
- [Many copies from a CSV](#4-many-copies-from-a-csv)
- [Tables and charts](#5-tables-and-charts)
- [Page layout](#6-page-layout)
- [Equations and cross-references](#7-equations-and-cross-references)
- [Clean before sharing](#8-clean-before-sharing)

---

## 1. Review a contract

Find the paragraph ID, apply a tracked change and a comment in one atomic batch, then inspect revisions and comments:

```bash
astra create nda.docx --template letter
astra history nda.docx --init
astra inspect nda.docx --fidelity compact
```

Save `review.json` (replace `0AB8825D` with the paragraph ID shown by `inspect`):

```json
[
  { "action": "replace", "target": "0AB8825D", "find": "Dear", "text": "Hello", "trackChanges": true, "author": "Legal" },
  { "action": "comment", "operation": "insert", "target": "0AB8825D", "text": "Updated greeting.", "author": "Legal" }
]
```

```bash
astra batch nda.docx review.json
astra inspect nda.docx --include comments,revisions
```

To undo the edit later, run `astra revert nda.docx --steps 1`. To inspect tracked changes or comments in a PDF or PNG, add `--show-markup` to `astra export --format pdf` or `astra visual` (see [Security: review marks in renders](security.md#8-review-marks-in-renders)).

---

## 2. Write a report

Build a styled report from Markdown using a built-in template and a style guide:

```bash
astra create report.docx --template report --from-md report.md --style-guide corporate
```

Where `report.md` is standard Markdown:

```markdown
# Quarterly Report

## Summary

Revenue grew.

## Results

| Quarter | Status |
| --- | --- |
| Q1 | Done |
```

Check remaining cover placeholders with `astra fill report.docx`, and validate with `astra validate report.docx`.

---

## 3. Templates, brand, and fill

List built-in templates and style guides:

```bash
astra template list
astra guide list
astra guide show corporate
```

Create a report, inspect its placeholders, and fill them:

```bash
astra create report.docx --template report
astra fill report.docx
astra fill report.docx --set "client=Northwind" --set "author=Ada" --set "date=20 December 2026"
```

- **Custom brand guide:** run `astra guide init brand.md` and pass `--style-guide brand.md` (or set `"styleGuide": "./brand.md"` in `astra.json`).
- **Word file as template:** pass `--template company-template.docx` (`.docx`, `.dotx`, `.docm`, `.dotm`) to keep its styles, margins, and headers. Macro-enabled files are refused unless `--allow-macros` or `--strip-macros` is passed.
- **Image placeholder:** use `--set-image logo=logo.png`.

---

## 4. Many copies from a CSV

Use `astra batch --matrix` with a CSV file whose first line names the columns and `--out` containing `{{column}}`. In-place writes are refused for matrix runs.

If your document already holds `{{column}}` text where each value belongs (in the body, tables, headers, footers or notes), no operations file is needed:

```bash
astra batch template.docx --matrix vars.csv --out "out-{{name}}.docx"
```

A `{{name}}` in the document with no column refuses the whole run, and nothing is written. Text styled as code stays as written.

To fill a built-in template, whose places have their own names, pair each place with a column in an operations file:

`vars.csv`:

```csv
name,company
alice,Acme
bob,Northwind
```

`matrix.json`:

```json
[
  { "action": "replace", "target": "document", "find": "[Recipient name]", "all": true, "text": "{{name}}" },
  { "action": "replace", "target": "document", "find": "[Company name]", "all": true, "text": "{{company}}" }
]
```

```bash
astra create letter.docx --template letter
astra batch letter.docx matrix.json --matrix vars.csv --out "out-{{name}}.docx"
```

Each row runs as its own atomic batch and writes its own output file (`out-alice.docx`, `out-bob.docx`).

---

## 5. Tables and charts

Add a `Booktabs` table and a column chart in `ops.json`. Charts require real `categories` and `series` data (no placeholder values are invented):

```json
[
  { "action": "insert", "type": "table", "anchor": "end", "position": "after", "headers": ["Item", "Qty"], "rows": [["Sensor", "12"], ["Cable", "24"]], "tableStyle": "Booktabs" },
  { "action": "insert", "type": "chart", "anchor": "end", "position": "after", "chartType": "column", "title": "Sales", "categories": ["Q1", "Q2"], "series": [{ "name": "2026", "values": [12, 18] }] }
]
```

```bash
astra history report.docx --init
astra batch report.docx ops.json
```

Run `astra help batch table` and `astra help batch chart` to see cell selectors (`table:1:r2c1`, rows, columns, ranges), border options, shading, and chart styling keys.

---

## 6. Page layout

See [Page layout](page-layout.md) for paper sizes, margins, orientation, sections, per-section headers and footers, columns, page borders, and multi-level lists.

---

## 7. Equations and cross-references

Insert a numbered equation and a cross-reference to it in one batch (`kind: "eq"` and `label` without the `eq:` prefix):

```json
[
  { "action": "equation", "operation": "insert", "anchor": "end", "position": "after", "latex": "E = mc^2", "number": "auto", "label": "energy" },
  { "action": "insert", "type": "paragraph", "anchor": "end", "position": "after", "text": "See ", "id": "p_ref" },
  { "action": "field", "operation": "insertRef", "anchor": "p_ref", "kind": "eq", "label": "energy", "format": "full" }
]
```

```bash
astra create paper.docx --template blank
astra history paper.docx --init
astra batch paper.docx eq.json
astra inspect paper.docx --fidelity compact
```

`inspect` prints `(1) eq:energy E=mc^2` and `See Eq. (1)`. In Markdown import/compose, label equations, figures, tables, and headings with `{#eq:name}`, `{#fig:name}`, `{#tab:name}`, or `{#sec:name}`, and reference them with `@eq:name`. Run `astra help batch equation` and `astra help batch field` for numbering formats and chapter restarts.

---

## 8. Clean before sharing

Before sending a file outside your team, strip metadata, edit-session tags (RSIDs), authors, EXIF data, and detected personal data:

```bash
# For someone outside: accept tracked changes, remove comments, macros and hidden text, redact detected personal data
astra sanitize report.docx clean.docx --profile recipient --redact-pii

# A redline to send back: keep tracked changes and comments, remove names and metadata
# (add --hidden-text remove|keep if the document has hidden text)
astra sanitize report.docx keep.docx --revisions keep --comments keep
```

Important notes:

- **You choose what happens to review marks.** Names, ids, document properties and picture data are always removed. A document with tracked changes, comments, macros or hidden text is refused (`E_NEEDS_CHOICE`) until you say what to do with them. The command line, the MCP tool and both SDKs follow this rule.
- **Check what stays.** Picture descriptions, some field results and embedded files remain; the command lists what it finds.
- **Text changes only on request.** Without `--redact-pii` the visible text is left as it is.
- **What PII detection covers:** email addresses, phone numbers, US Social Security numbers, and 13 to 19 digit runs (card numbers). It does not detect names, postal addresses, or other national ID numbers — review the file yourself.
- **History keeps earlier text:** sanitizing writes a clean file, not a clean `.astra` history folder. Delete or protect the `.astra` folder separately if earlier text must not stay on disk.

See [CLI guide](cli-guide.md) for the full flag table and [Security](security.md#5-data-privacy--sanitization) for details.
