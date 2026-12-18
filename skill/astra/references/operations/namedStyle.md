# Operation `namedStyle`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `apply`, `create`, `modify`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "namedStyle" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "apply" \| "create" \| "modify" | yes | apply: put the style on target. create: make a style named styleName. modify: change the formatting of the style that styleName names. |
| `styleName` | string (1 to 128 characters) | yes |  |
| `target` | string (1 to 256 characters) or array of string (1 to 100 items) | no | apply: the paragraph ids that take the style. |
| `kind` | "paragraph" \| "character" \| "table" | no | create: a paragraph style (default), a character style, which formats words, or a table style. |
| `tableBorders` | object { top, bottom, left, right, insideH, insideV } | no | Table style: its lines around the table and between rows (insideH) and columns (insideV). |
| `headerRow` | object { bold, color, fill, borderBottom } | no | Table style: the look of the header row. |
| `bandFill` | string (up to 32 characters) | no | Table style: the fill of every other row. |
| `basedOn` | string (1 to 128 characters) | no | create, modify: the style this one builds on (default Normal, or DefaultParagraphFont for a character style). |
| `next` | string (1 to 128 characters) | no | create, modify: the paragraph style that follows when a person presses Enter. |
| `properties` | object { borderTop, borderBottom, borderLeft, borderRight, borderBox, fill, caps, smallCaps, letterSpacing, tabStops, bold, italic, underline, strikethrough, doubleStrikethrough, vertAlign, alignment, keepWithNext, keepLines, pageBreakBefore, contextualSpacing, color, fontSize, sz, fontFamily, highlight, lineSpacing, lineRule, spacingBefore, spacingAfter, indentLeft, indentRight, indentFirstLine, indentHanging } | no | (see below) |
| `match` | string (1 to 1000 characters) | no | With a character style: the words that take it |
| `matchAll` | boolean | no |  |
| `matchCase` | boolean | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

**`properties`**: create, modify: the formatting, with the keys of the style operation (bold, color, fontSize, fontFamily, alignment, spacingBefore, indentFirstLine, borderBottom, fill, tabStops, keepWithNext, caps ...).

## Notes

- apply on a table id puts a table style on it and clears lines and shading set on its cells, so the style shows. Booktabs is built in (a heavy line above and below, a light one under the header row); insert table takes it as tableStyle too.
- create with kind "table" takes properties for the text, tableBorders, headerRow and bandFill.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

namedStyle_apply:

```json
{"action":"namedStyle","operation":"apply","styleName":"Heading1","target":"<nodeId>"}
```

namedStyle_create:

```json
{"action":"namedStyle","operation":"create","styleName":"Pull Quote","basedOn":"Normal","properties":{"italic":true,"color":"7A1F3D","fontSize":"14pt","alignment":"center","indentLeft":"36pt"}}
```

namedStyle_modify:

```json
{"action":"namedStyle","operation":"modify","styleName":"Heading 1","properties":{"color":"112233","spacingAfter":"18pt"}}
```
