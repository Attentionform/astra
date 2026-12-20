---
name: astra
description: Read, edit, review and lay out Word (.docx) files with ASTra, keeping their formatting. Use for tracked changes, comments, tables, charts, a table of contents, headers and footers, page layout, style guides, a visual check of a page, and undo of an edit. Not for PDF, Excel, PowerPoint or Google Docs.
metadata:
  astra-version: "{{astraVersion}}"
---

# ASTra: edit Word documents

ASTra edits a `.docx` file in place and checks the result before it writes. You can use it two ways. Pick the one that is available.

- **MCP tools.** When the tools `open_document`, `inspect_document` and `execute_batch` are in your tool list, use them. A session keeps the document open, so many small edits are fast.
- **Command line.** Otherwise run `astra <command>` in the shell. Each command reads the file, does one job and writes it. Run `astra --help` for the list. Add `--json` to any command for output that a program can read.

Both give the same results: the same operations, the same node ids, the same checks.

Use one way per file. While a document is open with the MCP tools, do not change the file with `astra` commands: `save_document` then refuses with `E_CONFLICT`. Save and close first, or open it again.

## The loop

1. **Read the outline.** MCP `inspect_document` with `fidelity: "outline"`, or `astra inspect <file> --outline`. Do not read the whole document to find one paragraph.
2. **Find the node.** Search for a phrase (`search_content`, `astra search <file> "phrase"`), or zoom in on a node with `aroundNode` and `window` (`--around <id> --window <n>`). Every block has an id. Ids belong to the file as it is now: read them again after you open it again.
3. **Edit with operations.** Send a list of operations in one batch (`execute_batch`, `astra batch <file> ops.json`). The batch is all or nothing: if one operation fails, nothing changes and the reply says which one and what to do.
4. **Check.** Read the changed part again, or render the page (see `references/visual-check.md`).
5. **Save.** MCP: `save_document`. CLI: `batch` already wrote the file.

## Rules that save time

- Use the node ids from `inspect` or `search`. Never guess an id.
- Put every change you know about in one batch. One batch is one undo step.
- When a reply has a `remedy`, do what it says. It names the next call.
- A reply that says `nextOffset` has more rows. A reply that says `truncated` cut rows at your limit.
- To add several paragraphs, headings, lists or tables, write them as Markdown and use `compose_document` or `astra compose <file> part.md --anchor <id>`. It is shorter than one operation for each block.
- To fill a cover (title, subtitle, client, author, date) or any placeholder while composing, start the Markdown with `name: value` lines between two `---` lines.
- A `.md` file that is used again and again can be a template: `astra create out.docx --template ./file.md --var name=value` (see `astra help create`).
- When page images or PDF fail: `astra doctor` says what to install.
- To choose a template: `astra template list`, `astra template preview <name> --out page.png`. To see how one is built, or to make your own from it: `astra template recipe <name> [--page-size A4] [--style-guide <name>]` prints its operations for your page.
- To choose or write a style guide: `astra guide list`, `astra guide show <name>`, `astra guide init brand.md`.
- Use `trackChanges: true` when a person will review the edit (see `references/review.md`).

## Where to read next

Read only the file for your job.

| Job | File |
|---|---|
| Find text, read a long document cheaply | `references/reading-and-search.md` |
| Write operations, batches, Markdown | `references/editing-and-batches.md` |
| Tracked changes and comments | `references/review.md` |
| Tables and charts | `references/tables-and-charts.md` |
| Equations and their numbers | `references/operations/equation.md` |
| Footnotes and endnotes | `references/operations/footnote.md` |
| Cross-references, captions, numbering | `references/operations/field.md`, or `{#eq:x}` and `@eq:x` in Markdown (`astra help field`) |
| Table of contents, sections, headers, page setup | `references/toc-and-layout.md` |
| Style guides, units, colours | `references/styles-and-units.md` |
| Look at a page as an image | `references/visual-check.md` |
| Rebuild a document from a PDF | `references/rebuild-from-pdf.md` |
| Undo, redo, original file | `references/history-and-recovery.md` |
| Every field of every operation | `references/operations.md` |
