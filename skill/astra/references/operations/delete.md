# Operation `delete`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "delete" | yes |  |
| `target` | string (1 to 256 characters) or array of string (1 to 256 characters) (1 to 100 items) | yes |  |
| `strict` | boolean | no |  |
| `references` | "convert-to-text" \| "remove" | no | When something cited is deleted: keep its references as plain text, or remove them. Without this the delete is refused. |
| `trackChanges` | boolean | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

delete:

```json
{"action":"delete","target":"<nodeId>"}
```
