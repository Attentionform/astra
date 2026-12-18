# Operation `callout`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "callout" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `text` | string (1 to 100000 characters) | yes |  |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `id` | string (1 to 256 characters) | no |  |
| `title` | string (up to 1000 characters) | no |  |
| `theme` | string (up to 32 characters) | no |  |
| `position` | "before" \| "after" | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- theme is one of indigo, emerald, amber, slate, rose.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

callout:

```json
{"action":"callout","anchor":"<nodeId>","position":"after","theme":"amber","title":"Field note","text":"Callout body"}
```
