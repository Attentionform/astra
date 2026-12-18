# Operation `section`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `setColumns`, `split`, `merge`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "section" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "setColumns" \| "split" \| "merge" | yes |  |
| `target` | string (1 to 256 characters) | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `columns` | integer (1 to 12) | no | Number of columns (1 to 12). |
| `spacing` | number | no | Space between columns, in twips (default 720, half an inch). |
| `separator` | boolean | no |  |
| `fitMedia` | boolean | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- setColumns takes columns (1-12), spacing and separator; split and merge take no more.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

section_setColumns:

```json
{"action":"section","operation":"setColumns","columns":2,"spacing":720}
```

section_split:

```json
{"action":"section","operation":"split","target":"<nodeId>"}
```

section_merge:

```json
{"action":"section","operation":"merge","sectionIndex":1}
```
