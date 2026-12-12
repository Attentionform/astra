# Operation `namedStyle`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `apply`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "namedStyle" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "apply" | yes |  |
| `styleName` | string (1 to 128 characters) | yes |  |
| `target` | string (1 to 256 characters) or array of string (1 to 256 characters) (1 to 100 items) | no |  |
| `match` | string (1 to 1000 characters) | no | With a character style: the words that take it |
| `matchAll` | boolean | no |  |
| `matchCase` | boolean | no |  |
| `expectedVersion` | integer | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

namedStyle_apply:

```json
{"action":"namedStyle","operation":"apply","styleName":"Heading1","target":"<nodeId>"}
```
