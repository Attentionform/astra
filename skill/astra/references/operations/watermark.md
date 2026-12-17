# Operation `watermark`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "watermark" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `text` | string (up to 500 characters) | no |  |
| `color` | string (up to 16 characters) | no | (see below) |
| `fontSize` | number (0 to 500) or string | no | Text size in points (default 60). |
| `sz` | number (0 to 500) or string | no | Alias of fontSize: points. |
| `opacity` | number (0 to 1) | no | 0 (clear) to 1 (solid); default 0.3. |
| `rotation` | number | no | Degrees clockwise; default 315 (diagonal). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

**`color`**: Watermark colour: 6 hex digits, optionally with #, or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple. Any other value falls back to D1D5DB.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

watermark:

```json
{"action":"watermark","text":"DRAFT","color":"C0C0C0","opacity":0.5,"rotation":315}
```
