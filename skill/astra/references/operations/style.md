# Operation `style`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "style" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `target` | string (1 to 256 characters) or array of string (1 to 100 items) | yes |  |
| `properties` | object { borderTop, borderBottom, borderLeft, borderRight, borderBox, fill, caps, smallCaps, letterSpacing, tabStops, bold, italic, underline, strikethrough, doubleStrikethrough, vertAlign, alignment, keepWithNext, keepLines, pageBreakBefore, contextualSpacing, color, fontSize, sz, fontFamily, highlight, lineSpacing, lineRule, spacingBefore, spacingAfter, indentLeft, indentRight, indentFirstLine, indentHanging, match, matchAll, matchCase, regex } | no |  |
| `params` | object { borderTop, borderBottom, borderLeft, borderRight, borderBox, fill, caps, smallCaps, letterSpacing, tabStops, bold, italic, underline, strikethrough, doubleStrikethrough, vertAlign, alignment, keepWithNext, keepLines, pageBreakBefore, contextualSpacing, color, fontSize, sz, fontFamily, highlight, lineSpacing, lineRule, spacingBefore, spacingAfter, indentLeft, indentRight, indentFirstLine, indentHanging, match, matchAll, matchCase, regex } | no |  |
| `borderTop` | object { style, sz, color, space } | no | Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1). |
| `borderBottom` | object { style, sz, color, space } | no | Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1). |
| `borderLeft` | object { style, sz, color, space } | no | Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1). |
| `borderRight` | object { style, sz, color, space } | no | Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1). |
| `borderBox` | object { style, sz, color, space } | no | Paragraph border: line style (single), width in eighths of a point (12), colour, space to the text in points (1). |
| `fill` | "none" or string (up to 32 characters) | no | Paragraph background colour; 'none' removes it. |
| `caps` | boolean | no |  |
| `smallCaps` | boolean | no |  |
| `letterSpacing` | number or string | no | Space between letters, twips or "1pt"; negative is tighter. |
| `tabStops` | array of object { position, align, leader } (up to 64 items) | no | Tab stops from the left margin; replaces those of the paragraph. |
| `placeholder` | true or object { name } | no | The words are a placeholder: true, or {"name"} for the name that fill takes (letters, digits, _). |
| `bold` | boolean | no |  |
| `italic` | boolean | no |  |
| `underline` | boolean | no |  |
| `strikethrough` | boolean | no |  |
| `doubleStrikethrough` | boolean | no |  |
| `vertAlign` | "superscript" \| "subscript" \| "baseline" | no |  |
| `alignment` | "left" \| "center" \| "right" \| "both" \| "justify" | no |  |
| `keepWithNext` | boolean or any | no | true on, false off, null back to the style. |
| `keepLines` | boolean or any | no | true on, false off, null back to the style. |
| `pageBreakBefore` | boolean or any | no | true on, false off, null back to the style. |
| `contextualSpacing` | boolean or any | no | true on, false off, null back to the style. |
| `color` | string (up to 32 characters) | no | (see below) |
| `fontSize` | number (0 to 3276) or string | no | Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt. |
| `sz` | number (0 to 3276) or string | no | Font size: a number of half-points (24 is 12 pt) or a string in points such as "12pt"; at most 1638 pt. |
| `fontFamily` | string (up to 128 characters) | no |  |
| `highlight` | "yellow" \| "green" \| "cyan" \| "magenta" \| "blue" \| "red" \| "darkBlue" \| "darkCyan" \| "darkGreen" \| "darkMagenta" \| "darkRed" \| "darkYellow" \| "darkGray" \| "lightGray" \| "black" \| "white" \| "none" | no |  |
| `lineSpacing` | number or string | no | 240ths of a line (240 single, 360 one and a half, 480 double), or a fixed height such as "12pt". |
| `lineRule` | "auto" \| "exact" \| "atLeast" | no | With lineSpacing: exact or atLeast read it as a height ("12pt", or twips); "12pt" alone is exact. |
| `spacingBefore` | number or string | no | Twips (20 per point, so 240 is 12 pt), or a string in points such as "12pt". |
| `spacingAfter` | number or string | no | Twips (20 per point, so 240 is 12 pt), or a string in points such as "12pt". |
| `indentLeft` | number or string | no | Twips, "12pt", "10%" of the text width, or "margin" (left and right). |
| `indentRight` | number or string | no | Twips, "12pt", "10%" of the text width, or "margin" (left and right). |
| `indentFirstLine` | number or string | no | Twips, "12pt", "10%" of the text width, or "margin" (left and right). |
| `indentHanging` | number or string | no | Twips, "12pt", "10%" of the text width, or "margin" (left and right). |
| `match` | string (1 to 1000 characters) | no | Word-level span: style only this literal substring (run splitting); an absent match fails with E_NOT_FOUND. |
| `matchAll` | boolean | no | Style every occurrence of match (default false: first occurrence only). |
| `matchCase` | boolean | no | Case-sensitive match (default true: pass false for case-insensitive). |
| `regex` | boolean | no | match is a regular expression (default false). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

**`color`**: A colour: 6 hex digits such as FF0000 (optionally with #), "auto", a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

## Notes

- target may be a table, or a row, column or block of its cells: t_3F2A9C1B:r2, t_3F2A9C1B:c3, t_3F2A9C1B:r2c1-r5c3 (table:2:r1 by number).
- lineSpacing is 240ths of a line, or a height such as "12pt" (exact; lineRule atLeast for a least height).
- With regex:true, match is a regular expression; with a table or cells as target it is looked for in every cell (matchAll for every occurrence).
- fill is the paragraph background; caps, smallCaps and letterSpacing apply to letters; tabStops replaces the tab stops of the paragraph.
- With `match` the style applies to that text only (a word-level span; runs are split). matchAll styles every occurrence and matchCase:false ignores case. A match that is not there fails with E_NOT_FOUND.
- placeholder: true, or {"name":"client"}, makes the words of match (or the paragraph) a placeholder that fill replaces.
- With `match`, borderBox and fill go on the words (a box around them); alignment, spacing, indents and one side of a border go to the paragraph that holds them.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

style:

```json
{"action":"style","target":"<nodeId>","bold":true}
```

style_spacing:

```json
{"action":"style","target":"<nodeId>","alignment":"center","spacingBefore":240,"spacingAfter":120,"lineSpacing":360,"indentLeft":720}
```
