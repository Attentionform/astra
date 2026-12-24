# Editing and batches

An edit is an operation. You send a list of operations as one batch. The batch is checked against the schema first, applied in order, and validated as OOXML. If anything fails, nothing is written.

```bash
astra batch report.docx ops.json --out report.docx --force
```

MCP: pass the same list as `operations` to `execute_batch`, then call `save_document`.

## The common operations

Ids in the examples are placeholders. Take real ids from `inspect` or `search`.

```json
[
  { "action": "replace", "target": "3F2A9C10", "text": "New text for the whole paragraph" },
  { "action": "replace", "target": "3F2A9C10", "find": "old words", "text": "new words" },
  { "action": "replace", "target": "document", "find": "Acme", "all": true, "text": "Globex" },
  { "action": "insert", "type": "paragraph", "anchor": "3F2A9C10", "position": "after", "text": "A new paragraph" },
  { "action": "delete", "target": "3F2A9C10" },
  { "action": "move", "target": "3F2A9C10", "anchor": "7B41D2E5", "position": "after" },
  { "action": "style", "target": "3F2A9C10", "bold": true }
]
```

- `anchor` can be a node id, `start` or `end`. `position` is `before` or `after`.
- `replace` with `find` changes only those words and keeps the formatting of the rest of the paragraph.
- `text` is written as typed. With `"markdown": true` an `insert` of a paragraph, a `replace`, a `footnote` and an `endnote` read `**bold**`, `*italic*`, links and `\(formulas\)`, as table cells do.
- Every field of every operation is in `operations.md` and `operations/<action>.md`.
- MCP: the tool list shows `execute_batch` in a short form. Call `describe_operation` with `action` to get the exact fields, which are required, and examples. A call is still checked against the full schema.
- From the command line, `astra help batch <action>` prints the keys with their units, examples and address forms; `astra batch --schema <action>` prints the same as JSON.
- The reply to a batch names what it added (`createdNodeIds`, and `results` per operation). Edit those ids next without another `inspect`.
- `insert` of a paragraph takes `style` (its paragraph style). Other formatting is a `style` operation on the new `id`.

## Several blocks at once: Markdown

`compose_document` (MCP) and `astra compose` (CLI) add Markdown to the document at a place you choose. Headings, paragraphs, lists, tables, code, footnotes, callouts (`> [!NOTE]`) and images are read.

For the look of a printed paper: `lineSpacing` takes a length (`"12pt"`) with `lineRule` `exact` or `atLeast`, or a number of lines; `pageSetup` takes `hyphenation: true`; `footnote` and `endnote` take `mark` (`"*"`, `"†"`) in place of the number.

```bash
astra compose report.docx new-section.md --anchor 3F2A9C10 --position after
```

`astra create new.docx --from-md draft.md` and `astra import draft.md` make a new file from Markdown.

**Picture places (logos).** `image` `insert` with `"sample":"logo"` (instead of `filePath`/`fileData`) makes the place `logo`; `placeholder:{"name"}` names another. Put a real picture there with `fill` `values:{"logo":{"filePath":"logo.png"}}` (or `fileData`), which fills every place of that name, or with `image` `replace` at one target; on the command line `astra fill doc.docx --set-image logo=logo.png`. The picture fits inside the place and keeps its proportions. A picture goes into a table cell with the cell address as `anchor` (`table:1:r1c1`).

To make a placeholder, put `"placeholder":{"name":"client"}` (or `true`) on a `style` (with `match` for some words) or on an inserted paragraph. When the Markdown leaves placeholders, such as the cover fields of a template (`[Date]`, `[Client or audience]`), the result lists them in `placeholdersRemaining`, each with its `text` and a `target`. Fill them with one operation, `{"action":"fill","values":{"client":"Acme","date":"12 December 2026"}}`: a name is the slot, the label or its first words, and `all:true` fills every place a name stands for. The command line also prints them on one `NOTE` line.

## Batch options

| Need | MCP | Command line |
|---|---|---|
| See every failure of a batch at once | `sequential: false` (the batch still changes nothing) | `--stream --on-error continue` (each line is its own batch) |
| See what would change, without writing | nothing is written until `save_document` | `--dry-run` |
| Another output file | `save_document` `outPath` | `--out <file>` |
| Images from a folder | `allowedDir` | `--allowed-dir <dir>` |
| A house style | `styleGuide` | `--style-guide <name\|path>` |
| One backup before the first write | | `--backup` |

## After an edit

- A reply lists `warnings`, `revisionsPending` (tracked changes still open) and `normalized` (repairs ASTra made). Read them.
- The ids of blocks you just added come back in the reply. A table of an opened file has an id such as `t_3F2A9C1B`, and `table:N` names the Nth table. A table that a batch added has no number inside that batch: give its insert an `id` and target that.

## Many steps on one document from the command line

Each `astra batch <docx>` starts a process and writes the file. For a long edit, keep the document open:

```bash
astra session open report.docx              # prints SESSION sess_...
astra session batch sess_... ops.json       # repeat as often as you like
astra session call sess_... inspect_document '{"fidelity":"compact"}'
astra session save sess_...                 # the file changes only here
astra session close sess_...
```

A background process holds the document. If it stops or crashes, the edits you did not save are lost, and the next command says so: open the document again and redo them. Save often. `astra session stop` refuses while sessions are open; `--force` drops them.
