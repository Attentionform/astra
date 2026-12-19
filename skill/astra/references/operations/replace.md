# Operation `replace`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "replace" | yes |  |
| `target` | string (1 to 256 characters) | yes |  |
| `text` | string (up to 500000 characters) | yes |  |
| `markdown` | boolean | no | Read text as inline Markdown (**bold**, *italic*, links) with \(formulas\), as a table cell does. Without it, text is written as typed. |
| `find` | string (1 to 1000 characters) | no | Replace only this text; text takes its place. |
| `occurrence` | integer (at least 1) | no | With find: which match, from 1. |
| `all` | boolean | no | With find: every match. |
| `matchCase` | boolean | no | With find: default true. |
| `preserveFormatting` | boolean | no |  |
| `removeFields` | boolean | no | Allows turning a field (page number, reference, date) into plain text. |
| `trackChanges` | boolean | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `fontSize` | number (0 to 3276) or string | no | Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt. |
| `sz` | number (0 to 3276) or string | no | Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- With `find` (plus occurrence or all) only that text changes. The target may be a cell, a table id or "document", which is the body, headers, footers, footnotes and endnotes, as Replace All in Word.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

replace:

```json
{"action":"replace","target":"<nodeId>","text":"New text"}
```

replace_find:

```json
{"action":"replace","target":"<nodeId>","find":"old words","occurrence":1,"text":"new words"}
```

replace_document:

```json
{"action":"replace","target":"document","find":"Acme","all":true,"matchCase":false,"text":"Globex"}
```
