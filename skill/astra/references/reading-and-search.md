# Reading and search

Read as little as you need. Each step below costs more than the one before it.

| You want | MCP | Command line |
|---|---|---|
| The shape of the document | `inspect_document` `fidelity: "outline"` | `astra inspect <file> --outline` |
| Its size | `get_stats` | `astra stats <file>` |
| What is left to fill | `inspect_document`, field `placeholders`; `include: ["placeholders"]` for every place | `astra inspect <file>`; `--include placeholders` |
| Header and footer text, with ids | `inspect_document`, field `headersAndFooters` | `astra inspect <file>`, the lines after the rows |
| Where a phrase is | `search_content` | `astra search <file> "phrase"` |
| The rows around a node | `aroundNode`, `window` | `--around <id> --window <n>` |
| A range of rows | `offset`, `limit` | `--offset <n> --limit <n>` |
| Shorter rows | `maxTextLength` | `--max-text <n>` |
| A reply under a size | `maxTokens` | `--max-tokens <n>` |
| One page section, or one node | `sectionId` | `--section <id>` |
| Run and paragraph formatting | `fidelity: "full"` with `sectionId` | `--fidelity full --section <id>` |
| The text as prose, without ids | `export_document` `format: "markdown"` | `astra export <file> --format markdown` |

`--around` cannot be combined with `--offset` or `--limit`. `limit` is at most 200 for each call.

```bash
astra inspect report.docx --outline
astra search report.docx "payment terms" --scope all
astra inspect report.docx --around 3F2A9C10 --window 5
```

## What the outline lists

A heading is a body paragraph whose style id contains `heading`, `title` or `subtitle`. A style with another name (for example `Kapitel`) is not listed, and a paragraph inside a table cell is not listed. The `Section` column names the headings above a row, joined with ` > `.

## Search

- A search is literal and not case sensitive. Add `--regex` for a regular expression and `--case-sensitive` to match case.
- `--scope` is `body` (default), `comments` or `all`.
- Text that a tracked change deleted is left out. Add `--include-deleted` to find it.
- Use `--section <heading>` to search under one heading.
- A hit gives the node id and a preview centred on the match. Follow `nextOffset` with `--offset` for more hits.

## Reading review marks

`inspect` with `include: ["comments", "revisions"]` (`--include comments,revisions`) lists the comments and the tracked changes, with ids. A paragraph that a tracked change deleted shows `[DEL]`.
