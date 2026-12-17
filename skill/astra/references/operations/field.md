# Operation `field`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insertTOC`, `insertPageNumber`, `insertWordCount`, `updateFields`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "field" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insertTOC" \| "insertPageNumber" \| "insertWordCount" \| "updateFields" | yes |  |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `position` | "before" \| "after" | no |  |
| `title` | string (up to 1000 characters) | no |  |
| `levels` | integer (1 to 9) | no | Table of contents: heading levels to list, 1 to 9. |
| `placeholderText` | string (1 to 1000 characters) | no | insertTOC: show this text until Word builds the entries; no heading is needed. |
| `target` | "body" \| "header" \| "footer" | no |  |
| `pageType` | "default" \| "first" \| "even" | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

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

field_updateFields:

```json
{"action":"field","operation":"updateFields"}
```
