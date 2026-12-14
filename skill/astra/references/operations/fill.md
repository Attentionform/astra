# Operation `fill`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "fill" | yes |  |
| `values` | object | yes | (see below) |
| `all` | boolean | no | Fill every place a name stands for. |
| `trackChanges` | boolean | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |

**`values`**: Placeholder name to its text; a picture place takes {"filePath"} or {"fileData"}. A name is the slot, the whole label or its first words; name@<id> picks one place.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

fill:

```json
{"action":"fill","values":{"client":"Acme","date":"12 December 2026"}}
```
