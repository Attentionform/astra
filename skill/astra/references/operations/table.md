# Operation `table`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `updateCell`, `setCaption`, `addRow`, `deleteRow`, `addColumn`, `deleteColumn`, `mergeCells`, `splitCell`, `setBorder`, `setShading`, `setColumnWidths`, `setColumnWidth`, `setHeaderRepeat`, `setCantSplit`, `setVerticalAlign`, `setCellShading`, `setRowHeight`, `setRowHeights`, `setTableWidth`, `setCellAlignment`, `setTableAlignment`, `setCellPadding`, `setCellTextColor`, `setKeepTogether`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "table" | yes |  |
| `target` | string (1 to 256 characters) | no |  |
| `tableId` | string (1 to 256 characters) | no |  |
| `operation` | "updateCell" \| "setCaption" \| "addRow" \| "deleteRow" \| "addColumn" \| "deleteColumn" \| "mergeCells" \| "splitCell" \| "setBorder" \| "setShading" \| "setColumnWidths" \| "setColumnWidth" \| "setHeaderRepeat" \| "setCantSplit" \| "setVerticalAlign" \| "setCellShading" \| "setRowHeight" \| "setRowHeights" \| "setTableWidth" \| "setCellAlignment" \| "setTableAlignment" \| "setCellPadding" \| "setCellTextColor" \| "setKeepTogether" | no | (see below) |
| `op` | "updateCell" \| "setCaption" \| "addRow" \| "deleteRow" \| "addColumn" \| "deleteColumn" \| "mergeCells" \| "splitCell" \| "setBorder" \| "setShading" \| "setColumnWidths" \| "setColumnWidth" \| "setHeaderRepeat" \| "setCantSplit" \| "setVerticalAlign" \| "setCellShading" \| "setRowHeight" \| "setRowHeights" \| "setTableWidth" \| "setCellAlignment" \| "setTableAlignment" \| "setCellPadding" \| "setCellTextColor" \| "setKeepTogether" | no | Alias of operation. |
| `trackChanges` | boolean | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `params` | object | no |  |
| `rowIndex` | integer | no | Row number, counting from 1 (row 1 is the first row, usually the header). |
| `colIndex` | integer | no | Column number, counting from 1. |
| `row` | integer | no | Alias of rowIndex (counting from 1). |
| `col` | integer | no | Alias of colIndex (counting from 1). |
| `columnIndex` | integer | no | Alias of colIndex (counting from 1). |
| `match` | string (1 to 1000 characters) | no | setCellShading, setCellTextColor, setCellAlignment, setVerticalAlign: only the cells whose text holds this. |
| `matchCase` | boolean | no | With match: default true. |
| `regex` | boolean | no | With match: it is a regular expression. |
| `text` | string (up to 100000 characters) | no |  |
| `removeFields` | boolean | no | updateCell, setCaption: as in replace. |
| `cells` | array of string (up to 100 items) | no | addRow: the text of the new cells, from the first column. |
| `afterIndex` | integer | no | addRow: insert after this row number, 0 for above the first; addColumn: after this column number (counting from 1; default the last). |
| `index` | integer | no | deleteRow, deleteColumn: the number to remove. |
| `fill` | string (up to 32 characters) | no | (see below) |
| `headerFill` | string (up to 32 characters) | no | (see below) |
| `zebra` | boolean | no |  |
| `textColor` | string (up to 32 characters) | no | (see below) |
| `widths` | array of number (up to 100 items) or array of string (up to 100 items) | no | Column widths, one each: twips (1440 per inch), or shares of the table width such as "30%". |
| `columnWidths` | array of number (up to 100 items) or array of string (up to 100 items) | no | Column widths, one each: twips (1440 per inch), or shares of the table width such as "30%". |
| `width` | integer (1 to 100000000) or string (up to 32 characters) | no | A number (EMU for a picture, twips for a table), "text" or "column" (the text column), "page", "50%" or "120mm". |
| `indent` | integer or string (up to 32 characters) | no | setTableAlignment: distance from the left margin. |
| `height` | integer (at least 1) | no | setRowHeight: twips (1440 per inch). |
| `rule` | "atLeast" \| "exact" \| "auto" | no |  |
| `widthIn` | number | no | setTableWidth: inches; give one of widthIn, widthPercent, widthTwips. |
| `widthPercent` | number | no | setTableWidth: 1 to 100, of the text width. |
| `widthTwips` | integer | no | setTableWidth: twips (1440 per inch). |
| `columns` | "scale" \| "keep" or integer (1 to 63) | no | setTableWidth: scale (default) or keep. splitCell: how many columns. |
| `rows` | integer (1 to 63) | no | splitCell: how many rows (a divisor of the rows a merged cell covers). |
| `heightIn` | number | no | setRowHeights: inches; or heightTwips; none with rule auto. |
| `heightTwips` | integer | no | setRowHeights: twips (1440 per inch); or heightIn. |
| `border` | string (up to 32 characters) | no |  |
| `val` | string (up to 16 characters) | no | setBorder: the line style (default single); none or nil removes. |
| `color` | string (up to 32 characters) | no | (see below) |
| `sz` | integer (1 to 96) | no | Border width in eighths of a point (8 is 1 pt), a whole number from 1 to 96. |
| `vAlign` | string (up to 16 characters) | no |  |
| `align` | "left" \| "center" \| "right" | no |  |
| `alignment` | "left" \| "center" \| "right" | no |  |
| `padding` | integer or object { top, left, bottom, right } | no | Space inside each cell, in twips: one number for all sides, or {top, left, bottom, right}. |
| `fromRow` | integer | no | mergeCells: first row of the range. |
| `fromCol` | integer | no | mergeCells: first column of the range. |
| `toRow` | integer | no | mergeCells: last row (default fromRow). |
| `toCol` | integer | no | mergeCells: last column (default fromCol). |
| `captionText` | string (up to 5000 characters) | no |  |
| `label` | string (1 to 30 characters) | no | With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures. |
| `startAt` | integer (1 to 32767) | no | With label: the number this caption takes; the later captions count on from it. |
| `captionPosition` | "above" \| "below" | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

**`operation`**: Parameters each operation reads (row and col count from 1): updateCell(row,col,text,removeFields); setCaption(captionText,captionPosition,label,startAt,removeFields); addRow(afterIndex,cells); deleteRow(index,row); addColumn(afterIndex,width); deleteColumn(index,col); mergeCells(fromRow,fromCol,toRow,toCol); splitCell(row,col,columns,rows); setBorder(row,col,border,color,sz,size,val); setShading(fill,headerFill,zebra,textColor); setColumnWidths(widths,columnWidths); setColumnWidth(width,w,col); setHeaderRepeat(row); setCantSplit; setVerticalAlign(vAlign,alignment,row,col,match,matchCase,regex); setCellShading(row,col,fill,textColor,match,matchCase,regex); setRowHeight(height,rule,row); setRowHeights(heightIn,heightTwips,rule); setTableWidth(widthIn,widthPercent,widthTwips,width,columns); setCellAlignment(align,alignment,row,col,match,matchCase,regex); setTableAlignment(align,alignment,indent); setCellPadding(padding,row,col); setCellTextColor(color,textColor,row,col,match,matchCase,regex); setKeepTogether.

**`fill`**: A colour: 6 hex digits such as FF0000 (optionally with #), a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

**`headerFill`**: A colour: 6 hex digits such as FF0000 (optionally with #), a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

**`textColor`**: A colour: 6 hex digits such as FF0000 (optionally with #), a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

**`color`**: A colour: 6 hex digits such as FF0000 (optionally with #), "auto", a palette name (primary, secondary, accent, neutral-dark, neutral-light), or one of: red, green, blue, black, white, yellow, orange, gray, grey, purple.

## Notes

- updateCell, addRow and setCaption read the inline marks of insert table: **bold**, *italic*, ~~strike~~, `code`, links, <sup>, <sub>, <u> and \(formula\). Write \* or \_ for the character itself. Text without marks keeps the formatting of the text that stays.
- setCellShading, setCellTextColor, setCellAlignment and setVerticalAlign also take a row, a column or a block of cells as the target: t_3F2A9C1B:r2, t_3F2A9C1B:c3 or t_3F2A9C1B:r2c1-r5c3. With match (and regex) they change only the cells whose text holds it.
- addRow gives each new cell the look of the cell above it (bold, colour, size).
- mergeCells keeps the text of every cell, one paragraph each, and warns; run updateCell on the first cell to show one text.
- setTableWidth width "text" or "column" is the width of the text column the table stands in.
- setCaption with label numbers the caption by a field, in document order: a number typed in captionText is replaced.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

table_updateCell:

```json
{"action":"table","operation":"updateCell","target":"<tableNodeId>","rowIndex":1,"colIndex":1,"text":"Cell"}
```

table_setCaption:

```json
{"action":"table","operation":"setCaption","target":"<tableNodeId>","captionText":"Table 1: Results","captionPosition":"above"}
```

table_addRow:

```json
{"action":"table","operation":"addRow","target":"<tableNodeId>","afterIndex":1,"cells":["a","b"]}
```

table_deleteRow:

```json
{"action":"table","operation":"deleteRow","target":"<tableNodeId>","index":2}
```

table_addColumn:

```json
{"action":"table","operation":"addColumn","target":"<tableNodeId>","afterIndex":1}
```

table_deleteColumn:

```json
{"action":"table","operation":"deleteColumn","target":"<tableNodeId>","index":2}
```

table_mergeCells:

```json
{"action":"table","operation":"mergeCells","target":"<tableNodeId>","fromRow":1,"fromCol":1,"toRow":1,"toCol":2}
```

table_splitCell:

```json
{"action":"table","operation":"splitCell","target":"<tableNodeId>","rowIndex":1,"colIndex":1,"columns":2}
```

table_setBorder:

```json
{"action":"table","operation":"setBorder","target":"<tableNodeId>","border":"all","sz":8,"color":"1F2937"}
```

table_setShading:

```json
{"action":"table","operation":"setShading","target":"<tableNodeId>","headerFill":"1E3A8A","zebra":true}
```

table_setColumnWidths:

```json
{"action":"table","operation":"setColumnWidths","target":"<tableNodeId>","widths":[3000,3000]}
```

table_setColumnWidth:

```json
{"action":"table","operation":"setColumnWidth","target":"<tableNodeId>","colIndex":1,"width":3000}
```

table_setHeaderRepeat:

```json
{"action":"table","operation":"setHeaderRepeat","target":"<tableNodeId>","rowIndex":1}
```

table_setCantSplit:

```json
{"action":"table","operation":"setCantSplit","target":"<tableNodeId>"}
```

table_setVerticalAlign:

```json
{"action":"table","operation":"setVerticalAlign","target":"<tableNodeId>","rowIndex":1,"colIndex":1,"vAlign":"center"}
```

table_setCellShading:

```json
{"action":"table","operation":"setCellShading","target":"<tableNodeId>","rowIndex":1,"colIndex":1,"fill":"FFF2CC"}
```

table_setRowHeight:

```json
{"action":"table","operation":"setRowHeight","target":"<tableNodeId>","rowIndex":1,"height":400,"rule":"atLeast"}
```

table_setRowHeights:

```json
{"action":"table","operation":"setRowHeights","target":"<tableNodeId>","heightIn":0.4,"rule":"atLeast"}
```

table_setTableWidth:

```json
{"action":"table","operation":"setTableWidth","target":"<tableNodeId>","width":"page"}
```

table_setCellAlignment:

```json
{"action":"table","operation":"setCellAlignment","target":"<tableNodeId>","rowIndex":1,"colIndex":2,"align":"right"}
```

table_setTableAlignment:

```json
{"action":"table","operation":"setTableAlignment","target":"<tableNodeId>","align":"center"}
```

table_setCellPadding:

```json
{"action":"table","operation":"setCellPadding","target":"<tableNodeId>","padding":100}
```

table_setCellTextColor:

```json
{"action":"table","operation":"setCellTextColor","target":"<tableNodeId>","rowIndex":1,"colIndex":1,"color":"C00000"}
```

table_setKeepTogether:

```json
{"action":"table","operation":"setKeepTogether","target":"<tableNodeId>"}
```
