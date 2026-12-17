# Operation `bookmark`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "bookmark" | yes |  |
| `operation` | "insert" | no |  |
| `target` | string (1 to 256 characters) | yes |  |
| `text` | string (up to 5000 characters) | no |  |
| `url` | string (up to 2000 characters) | no |  |
| `bookmarkName` | string (up to 256 characters) | no |  |
| `name` | string (up to 256 characters) | no |  |
| `at` | "start" \| "end" | no | Mark the start or end of the block instead of holding its text. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

bookmark_insert:

```json
{"action":"bookmark","operation":"insert","target":"<nodeId>","name":"intro"}
```
