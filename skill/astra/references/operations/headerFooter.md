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
| `sectionIndex` | integer (at least 1) | no | The section, counted from 1. Without it: every section except a cover that bleeds to the paper edge; a first-page header or footer is that of section 1. |
| `alignment` | "left" \| "center" \| "right" | no | Places a text without tabs. Not with a tab in text: the tabs already place their parts. |
| `numberFormat` | string (up to 32 characters) | no |  |
| `placeholder` | true or object { name } | no | The words are a placeholder: true, or {"name"} for the name that fill takes (letters, digits, _). |
| `match` | string (1 to 1000 characters) | no | With placeholder: the words of the text that are the placeholder (all of them when left out). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- {title}, {page}, {pages} and {date} in text become live fields.
- Without sectionIndex it writes every section except a full-bleed cover (pageType first: section 1). With sectionIndex it writes one section; later sections without their own show it too.
- A tab splits the text into left and right, or left, centre and right.
- pageType 'even' switches on different odd and even pages for the whole document: the default header and footer then show on odd pages only.
- placeholder (true, or {"name"}) with match makes those words of the text a place that fill takes; without match, all the text.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

headerFooter_set:

```json
{"action":"headerFooter","operation":"set","targetType":"footer","text":"Confidential","alignment":"center"}
```

headerFooter_place:

```json
{"action":"headerFooter","operation":"set","targetType":"header","text":"Surname / {title} / {page}","alignment":"right","placeholder":{"name":"surname"},"match":"Surname"}
```

headerFooter_remove:

```json
{"action":"headerFooter","operation":"remove","targetType":"header","pageType":"default"}
```
