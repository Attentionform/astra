# Operation `field`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insertTOC`, `insertPageNumber`, `insertWordCount`, `insertRef`, `setLabel`, `setNumbering`, `updateFields`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "field" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insertTOC" \| "insertPageNumber" \| "insertWordCount" \| "insertRef" \| "setLabel" \| "setNumbering" \| "updateFields" | yes |  |
| `equationFormat` | string (3 to 34 characters) | no | setNumbering: '({n})' (default), '[{n}]', '{n}' or '({chapter}.{n})'. |
| `restart` | "none" \| "heading1" \| "heading2" | no | setNumbering: start equation numbers again after these headings. |
| `prefixes` | object { eq, fig, tab, sec } | no | setNumbering: the words of 'full' references. |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `offset` | integer | no | insertRef: character position in the paragraph; the end without it. setLabel on a footnote: the mark at or after it. A formula counts as no characters. |
| `kind` | "eq" \| "fig" \| "tab" \| "sec" \| "fn" \| "page" | no | insertRef and setLabel: what is cited. |
| `label` | string (1 to 30 characters) | no | insertRef and setLabel: its name; letters, digits, _ - :. |
| `format` | "number" \| "bracketed" \| "mark" \| "full" \| "page" | no | insertRef: '3', '(3)', a footnote mark, 'Figure 3' or the page number. |
| `strict` | boolean | no | insertRef: refuse an unknown label instead of writing '??'. |
| `position` | "before" \| "after" | no |  |
| `title` | string (up to 1000 characters) | no |  |
| `levels` | integer (1 to 9) | no | Table of contents: heading levels to list, 1 to 9. |
| `placeholderText` | string (1 to 1000 characters) | no | insertTOC: show this text until Word builds the entries; no heading is needed. |
| `target` | "body" \| "header" \| "footer" | no |  |
| `pageType` | "default" \| "first" \| "even" | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- insertPageNumber in a header or footer writes "Page X of Y"; in the body it writes the number alone. For other words use headerFooter with {page} and {pages}.
- setLabel names a heading (kind sec), a paragraph (page), a footnote mark (fn), a numbered caption (fig, tab) or a numbered equation (eq). Equations, captions (setCaption) and footnote inserts also take label.
- insertRef writes a Word cross-reference to a label (a section without a heading number shows the heading text): format number (default), bracketed, full ("Figure 2"), page, or mark (footnotes, their default). offset places it in the paragraph; a table cell address is a paragraph too.
- Numbers and references follow the document: they are computed again when a batch adds, moves or deletes what they count. Deleting something cited is refused unless the delete says references: "convert-to-text" or "remove".
- setNumbering: equationFormat such as ({n}), [{n}] or ({chapter}.{n}) (needs numbered Heading 1), restart, and prefixes for full references. Page numbers are estimates until Word updates fields (F9, or printing).

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

field_insertTOC:

```json
{"action":"field","operation":"insertTOC","anchor":"<nodeId>","position":"after","title":"Contents","levels":3}
```

field_insertPageNumber:

```json
{"action":"field","operation":"insertPageNumber","target":"footer"}
```

field_insertWordCount:

```json
{"action":"field","operation":"insertWordCount","anchor":"<nodeId>","position":"after"}
```

field_insertRef:

```json
{"action":"field","operation":"insertRef","anchor":"<nodeId>","kind":"eq","label":"softmax","format":"bracketed"}
```

field_setLabel:

```json
{"action":"field","operation":"setLabel","anchor":"<nodeId>","kind":"sec","label":"model"}
```

field_setNumbering:

```json
{"action":"field","operation":"setNumbering","equationFormat":"[{n}]"}
```

field_updateFields:

```json
{"action":"field","operation":"updateFields"}
```
