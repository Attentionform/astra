# Operation `hyperlink`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "hyperlink" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insert" | no |  |
| `target` | string (1 to 256 characters) | yes |  |
| `text` | string (up to 5000 characters) | no |  |
| `url` | string (up to 2000 characters) | no |  |
| `bookmarkName` | string (up to 256 characters) | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

hyperlink_insert:

```json
{"action":"hyperlink","operation":"insert","target":"<nodeId>","text":"Project page","url":"https://example.com"}
```
