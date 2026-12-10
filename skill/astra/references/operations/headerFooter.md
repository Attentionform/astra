# Operation `headerFooter`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `set`, `remove`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "headerFooter" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "set" \| "remove" | yes |  |
| `targetType` | "header" \| "footer" | yes |  |
| `pageType` | "default" \| "first" \| "even" | no |  |
| `text` | string (up to 50000 characters) | no |  |
| `xmlContent` | string (up to 500000 characters) | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `alignment` | "left" \| "center" \| "right" | no |  |
| `numberFormat` | string (up to 32 characters) | no |  |
| `expectedVersion` | integer | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

headerFooter_set:

```json
{"action":"headerFooter","operation":"set","targetType":"footer","text":"Confidential","alignment":"center"}
```

headerFooter_remove:

```json
{"action":"headerFooter","operation":"remove","targetType":"header","pageType":"default"}
```
