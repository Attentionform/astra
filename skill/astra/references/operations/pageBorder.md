# Operation `pageBorder`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "pageBorder" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `style` | string (up to 32 characters) | no |  |
| `sz` | integer (1 to 96) | no | Border width in eighths of a point (8 is 1 pt), a whole number from 1 to 96. |
| `fontSize` | number (0 to 3276) or string | no | Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt. |
| `color` | string (up to 32 characters) | no | (see below) |
| `marginOffset` | "page" \| "text" | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `target` | string (1 to 256 characters) | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

**`color`**: A colour: 6 hex digits such as FF0000 (optionally with #), "auto", a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

pageBorder:

```json
{"action":"pageBorder","style":"single","sz":8,"color":"1F2937","marginOffset":"page"}
```
