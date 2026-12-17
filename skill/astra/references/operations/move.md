# Operation `move`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "move" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `target` | string (1 to 256 characters) or array of string (1 to 256 characters) (1 to 100 items) | yes |  |
| `anchor` | string (1 to 256 characters) | yes | A node id, or 'start' / 'end' for the first / last block. |
| `position` | "before" \| "after" | yes |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

move:

```json
{"action":"move","target":"<nodeId>","anchor":"<otherNodeId>","position":"after"}
```
