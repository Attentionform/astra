# Operation `footnote`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "footnote" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insert" | no |  |
| `anchor` | string (1 to 256 characters) | yes | A node id, or 'start' / 'end' for the first / last block. |
| `text` | string (1 to 50000 characters) | yes |  |
| `markdown` | boolean | no | Read text as inline Markdown (**bold**, *italic*, links) with \(formulas\), as a table cell does. Without it, text is written as typed. |
| `id` | string (1 to 256 characters) | no |  |
| `offset` | integer | no | Characters into the paragraph where the mark goes (default: its end). A formula counts as no characters. |
| `label` | string (1 to 30 characters) | no | A name to cite the footnote by (field insertRef, kind fn). |
| `mark` | string (1 to 10 characters) | no | Your own mark instead of the next number, such as * or †. Numbered notes do not count it. |
| `startAt` | integer (1 to 32767) | no | The number that the first footnote of the document takes; the later ones count on. A setting of the whole document. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- A client `id` is accepted.
- anchor is a paragraph or a table cell (t_3F2A9C1B:r2c1).
- text is written as it is given. For a formula or bold words in a note, write the note with compose ([^1] and [^1]: ...).
- To change the text of a note later, search for words of it: replace, style, namedStyle and clearFormat take the [paragraph: <id>] that search prints.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

footnote_insert:

```json
{"action":"footnote","operation":"insert","anchor":"<nodeId>","text":"Note text"}
```
