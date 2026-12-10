# Operation `clearFormat`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "clearFormat" | yes |  |
| `target` | string (1 to 256 characters) or array of string (1 to 256 characters) (1 to 100 items) | yes |  |
| `expectedVersion` | integer | no |  |
| `params` | object | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

clearFormat:

```json
{"action":"clearFormat","target":"<nodeId>"}
```
