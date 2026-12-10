# Operation `metadata`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `setProperties`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "metadata" | yes |  |
| `operation` | "setProperties" | yes |  |
| `title` | string (up to 5000 characters) | no |  |
| `creator` | string (up to 5000 characters) | no |  |
| `subject` | string (up to 5000 characters) | no |  |
| `description` | string (up to 5000 characters) | no |  |
| `keywords` | string (up to 5000 characters) | no |  |
| `category` | string (up to 5000 characters) | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

metadata_setProperties:

```json
{"action":"metadata","operation":"setProperties","title":"Quarterly report","creator":"A. Writer"}
```
