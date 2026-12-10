# Operation `footnote`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "footnote" | yes |  |
| `operation` | "insert" | no |  |
| `anchor` | string (1 to 256 characters) | yes | A node id, or 'start' / 'end' for the first / last block. |
| `text` | string (1 to 50000 characters) | yes |  |
| `id` | string (1 to 256 characters) | no |  |
| `offset` | integer | no |  |
| `expectedVersion` | integer | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

footnote_insert:

```json
{"action":"footnote","operation":"insert","anchor":"<nodeId>","text":"Note text"}
```
