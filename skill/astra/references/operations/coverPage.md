# Operation `coverPage`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "coverPage" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `title` | string (1 to 1000 characters) | yes | The title of the cover. |
| `template` | "report" \| "proposal" | no | The design: the cover of the report template (a band across the page, default) or of the proposal template (the accent colour at the right). |
| `subtitle` | string (up to 1000 characters) | no |  |
| `client` | string (up to 1000 characters) | no | Who it is prepared for (the client name). |
| `author` | string (up to 1000 characters) | no |  |
| `date` | string (up to 100 characters) | no | Text such as "12 December 2026". Left out, the place stays for fill. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object { template, title, subtitle, client, author, date } | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

coverPage:

```json
{"action":"coverPage","template":"proposal","title":"Annual report","subtitle":"Fiscal year 2026","client":"Example Corp","author":"A. Writer","date":"2 November 2026"}
```
