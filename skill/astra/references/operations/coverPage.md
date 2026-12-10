# Operation `coverPage`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "coverPage" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `title` | string (1 to 1000 characters) | yes |  |
| `template` | "modern_minimalist" \| "corporate_navy" \| "academic" \| "executive" | no |  |
| `subtitle` | string (up to 1000 characters) | no |  |
| `author` | string (up to 500 characters) | no |  |
| `organization` | string (up to 500 characters) | no |  |
| `org` | string (up to 500 characters) | no |  |
| `date` | string (up to 100 characters) | no |  |
| `topSpacingBefore` | integer | no |  |
| `dividerSpacingAfter` | integer | no |  |
| `metaSpacingAfter` | integer | no |  |
| `expectedVersion` | integer | no |  |
| `params` | object { topSpacingBefore, dividerSpacingAfter, metaSpacingAfter } | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

coverPage:

```json
{"action":"coverPage","title":"Annual report","template":"corporate_navy","subtitle":"Fiscal year 2026","author":"A. Writer","organization":"Example Corp","date":"2026-11-02"}
```
