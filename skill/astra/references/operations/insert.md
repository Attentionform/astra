# Operation `insert`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "insert" | yes |  |
| `type` | "paragraph" \| "pageBreak" \| "sectionBreak" \| "table" \| "xml" \| "divider" \| "horizontalRule" \| "image" \| "chart" | yes |  |
| `anchor` | string (1 to 256 characters) | no | (see below) |
| `position` | "before" \| "after" | no |  |
| `text` | string (up to 500000 characters) | no |  |
| `markdown` | boolean | no | Read text as inline Markdown (**bold**, *italic*, links) with \(formulas\), as a table cell does. Without it, text is written as typed. |
| `xml` | string (up to 500000 characters) | no |  |
| `id` | string (1 to 256 characters) | no |  |
| `placeholder` | true or object { name } | no | The words are a placeholder: true, or {"name"} for the name that fill takes (letters, digits, _). |
| `headers` | array of (string or array of string) (up to 100 items) | no | Table header row (repeats on each page). With rows and no headers the table has no header row. |
| `rows` | array of (array of (string or array of string)) (up to 1000 items) | no | Table body rows; every row has as many cells as headers and as every other row. A cell is a text, or a list of texts for several paragraphs. |
| `cellPadding` | integer or object { top, left, bottom, right } | no | Space inside each cell, in twips: one number for all sides, or {top, left, bottom, right}. |
| `tableStyle` | string (up to 128 characters) | no | Table: a table style of the document (default TableGrid). |
| `characterStyle` | string (1 to 128 characters) | no | Paragraph: a character style for the new text, such as Strong. |
| `style` | string (1 to 128 characters) | no | Paragraph: its paragraph style, such as "Heading 1". |
| `widths` | array of integer (at least 1) (up to 100 items) or array of string (up to 100 items) | no | Table: column widths, one each: twips, or shares such as "30%". |
| `columnWidths` | array of integer (at least 1) (up to 100 items) or array of string (up to 100 items) | no | Table: column widths, one each: twips, or shares such as "30%". |
| `indent` | integer or string (up to 32 characters) | no | Table: distance from the left margin, twips or "10mm". |
| `columnAlign` | array of "left" \| "center" \| "right" (up to 100 items) | no | Table: the alignment of each column. |
| `borders` | "all" \| "none" | no | Table: 'none' for a table without lines. |
| `color` | string (up to 32 characters) | no | (see below) |
| `thickness` | number | no | Divider: thickness in eighths of a point (8 is 1 pt; default 12). |
| `lineStyle` | string (up to 32 characters) | no |  |
| `spacingBefore` | number or string | no | Twips (20 per point, so 240 is 12 pt), or a string in points such as "12pt". |
| `spacingAfter` | number or string | no | Twips (20 per point, so 240 is 12 pt), or a string in points such as "12pt". |
| `breakType` | "nextPage" \| "nextColumn" \| "continuous" \| "evenPage" \| "oddPage" | no | sectionBreak: where the next section starts (default nextPage). pageBreak: nextColumn for a column break. |
| `columns` | integer (1 to 12) | no | (see below) |
| `spacing` | number | no | sectionBreak with columns: space between the columns, in twips (default 720, half an inch). |
| `fileData` | string (up to 20000000 characters) | no |  |
| `sample` | "logo" | no | Instead of filePath or fileData: a sample logo, and the picture place 'logo' unless placeholder names another. |
| `width` | integer (1 to 100000000) or string (up to 32 characters) | no | A number (EMU for a picture, twips for a table), "text" or "column" (the text column), "page", "50%" or "120mm". |
| `height` | integer (1 to 100000000) or string (up to 32 characters) | no | A picture's height: EMU, or "20mm". |
| `widthEmu` | integer (1 to 100000000) | no | Width in EMU (914400 per inch). |
| `heightEmu` | integer (1 to 100000000) | no | Height in EMU (914400 per inch). |
| `widthIn` | number | no | Chart width in inches. |
| `heightIn` | number | no | Chart height in inches. |
| `chartType` | "column" \| "bar" \| "line" \| "pie" \| "doughnut" \| "area" \| "scatter" \| "combo" \| "columnStacked" \| "barStacked" \| "columnPercentStacked" \| "barPercentStacked" \| "bar3D" \| "line3D" \| "pie3D" \| "column3D" | no |  |
| `holeSize` | integer (1 to 90) | no | Doughnut hole, in percent of the diameter (1 to 90). |
| `title` | string (up to 1000 characters) | no |  |
| `categories` | array of string (up to 1000 items) | no |  |
| `series` | array of object { name, values, color } (up to 100 items) | no |  |
| `view3D` | object | no |  |
| `shape` | string (up to 32 characters) | no |  |
| `wrapMode` | "inline" \| "square" \| "tight" \| "through" \| "topAndBottom" \| "behindText" \| "inFrontOfText" | no |  |
| `x` | integer or string (up to 32 characters) | no | Floating picture: left, center, right, EMU or "20mm". |
| `y` | integer or string (up to 32 characters) | no | Floating picture: top, center, bottom, EMU or "20mm". |
| `relativeTo` | "page" \| "margin" | no | What x and y count from (default margin). |
| `captionText` | string (up to 5000 characters) | no |  |
| `label` | string (1 to 30 characters) | no | With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures. |
| `startAt` | integer (1 to 32767) | no | With label: the number this caption takes; the later captions count on from it. |
| `captionPosition` | "above" \| "below" | no |  |
| `keepTogether` | boolean | no |  |
| `headerBold` | boolean | no |  |
| `headerFill` | string (up to 32 characters) | no | (see below) |
| `zebraFill` | string (up to 32 characters) | no | (see below) |
| `altText` | string (up to 5000 characters) | no |  |
| `trackChanges` | boolean | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `target` | "body" \| "header" \| "footer" | no |  |
| `pageType` | "default" \| "first" \| "even" | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object { cellPadding } | no |  |

**`anchor`**: A node id from inspect_document, or 'start' / 'end' for the first / last block of the document (no inspect needed; '@start' and '@end' work too). With 'start', position defaults to 'before'; with 'end', to 'after'.

**`color`**: A colour: 6 hex digits such as FF0000 (optionally with #), "auto", a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

**`columns`**: sectionBreak: columns of the section that starts after the break (1 to 12); without it that section keeps the columns it had. Pass breakType continuous to change columns on the same page.

**`headerFill`**: A colour: 6 hex digits such as FF0000 (optionally with #), a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

**`zebraFill`**: A colour: 6 hex digits such as FF0000 (optionally with #), a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

## Notes

- A client `id` is accepted (insert, equation, footnote, chart and image accept it; other operations reject it).
- A table from type:"table" repeats its header row across pages.
- A cell of headers or rows may be a list of texts, one paragraph each. anchor may be a cell address (tableId:r1c2) to add a paragraph or a table inside that cell.
- Table look: tableStyle, widths, columnAlign (one per column) and borders:"none". The header row is bold unless headerBold is false.
- In a cell \\(...\\) is a formula (LaTeX); $...$ stays text. A paragraph insert and replace write those signs as typed: for a formula in a sentence use compose_document.
- color and spacingBefore/After set the look of a divider only; format a paragraph with a style operation on its id.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

insert_paragraph:

```json
{"action":"insert","type":"paragraph","anchor":"<nodeId>","position":"after","text":"New paragraph"}
```

insert_pageBreak:

```json
{"action":"insert","type":"pageBreak","anchor":"<nodeId>","position":"after"}
```

insert_sectionBreak:

```json
{"action":"insert","type":"sectionBreak","anchor":"<nodeId>","position":"after","breakType":"nextPage"}
```

insert_table:

```json
{"action":"insert","type":"table","anchor":"<nodeId>","position":"after","headers":["A","B"],"rows":[["1","2"]]}
```

insert_xml:

```json
{"action":"insert","type":"xml","anchor":"<nodeId>","position":"after","xml":"<w:p><w:r><w:t>Raw paragraph</w:t></w:r></w:p>"}
```

insert_divider:

```json
{"action":"insert","type":"divider","anchor":"<nodeId>","position":"after"}
```

insert_horizontalRule:

```json
{"action":"insert","type":"horizontalRule","anchor":"<nodeId>","position":"after"}
```
