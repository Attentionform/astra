# Tables and charts

Several paragraphs in a cell: give the cell as a list in `headers` or `rows` (`["From","Acme Ltd"]`), or `insert` with a cell address as `anchor` (`table:1:r1c1`, or `…:p2` to place next to a paragraph), which also puts a table inside a cell.

Look at insert: `tableStyle`, `widths` (twips per column), `columnAlign` (per column), `borders:"none"`. Lines of one row or cell: `table` `setBorder` with `rowIndex`/`colIndex`.

## Tables

Make a table with an `insert` operation, or write it in Markdown for `compose`.

```json
[
  { "action": "insert", "type": "table", "anchor": "3F2A9C10", "position": "after", "headers": ["Item", "Cost"], "rows": [["Licences", "1200"], ["Support", "300"]] }
]
```

Change a table with `action: "table"`, an `operation` and the `target` table id. Rows and columns count from 1.

```json
[
  { "action": "table", "operation": "updateCell", "target": "t_3F2A9C1B", "rowIndex": 2, "colIndex": 2, "text": "1500" },
  { "action": "table", "operation": "addRow", "target": "t_3F2A9C1B", "afterIndex": 2, "cells": ["Training", "800"] },
  { "action": "table", "operation": "setShading", "target": "t_3F2A9C1B", "headerFill": "1E3A8A", "zebra": true },
  { "action": "table", "operation": "setColumnWidths", "target": "t_3F2A9C1B", "widths": [5000, 2000] },
  { "action": "table", "operation": "setCaption", "target": "t_3F2A9C1B", "captionText": "Table 1: Costs", "captionPosition": "above" }
]
```

- Operations: `updateCell`, `setCaption`, `addRow`, `deleteRow`, `addColumn`, `deleteColumn`, `mergeCells`, `splitCell`, `setBorder`, `setShading`, `setColumnWidths`, `setColumnWidth`, `setHeaderRepeat`, `setCantSplit`, `setVerticalAlign`, `setCellShading`, `setRowHeight`, `setRowHeights`, `setTableWidth`, `setCellAlignment`, `setTableAlignment`, `setCellPadding`, `setCellTextColor`, `setKeepTogether`. Fields: `operations/table.md`.
- To number a caption so that references can cite it, add `label`. To start at another number, as when a part of a longer paper is rebuilt, add `startAt`; the later captions count on. `footnote` and `endnote` take `startAt` for the first note of the document.
- Widths and heights are in twips (1/20 of a point; 1440 = 1 inch) unless the field name says otherwise (`heightIn`, `widthPercent`).
- `updateCell` and `addRow` read the inline marks that `insert` reads: `**bold**`, `*italic*`, `<sup>`, `<sub>`, links and `\\(formula\\)`. Write `\\*` for a real asterisk.
- A row, column or block as target: `t_3F2A9C1B:r2`, `t_3F2A9C1B:c3`, `t_3F2A9C1B:r2c1-r5c3` (or `table:1:r2`). `style` takes them, and so do `setCellShading`, `setCellTextColor`, `setCellAlignment` and `setVerticalAlign`. One `style` op then does a whole row:
  `{ "action": "style", "target": "table:1:r1", "bold": true }`
- Shade every cell that holds a tick in one op: `{ "action": "table", "operation": "setCellShading", "target": "table:1", "match": "✓", "fill": "E6E6E6" }`
- Colour every citation in a table in one op: `{ "action": "style", "target": "table:1", "match": "\\[\\d+\\]", "regex": true, "matchAll": true, "color": "1F4E9C" }`
- A printed-paper look: `tableStyle: "Booktabs"` on insert, or `namedStyle` `apply` `Booktabs` on a table that is there.
- In a section with two columns, `setTableWidth` with `width: "column"` fits the table to the column.
- A cell text change with `trackChanges: true` is tracked. A change that Word has no tracked form for is applied without a mark, and the reply lists it in `notTracked`.
- To read a table, `inspect` shows it as a row with `[TBL]`. Use `--around <tableId>` to see the cells.
- Colours are six hex digits (`1E3A8A`) or a basic name.

## Charts

```json
[
  { "action": "chart", "operation": "insert", "anchor": "3F2A9C10", "chartType": "column", "title": "Quarterly revenue", "categories": ["Q1", "Q2"], "series": [{ "name": "Revenue", "values": [10, 20] }] },
  { "action": "chart", "operation": "update", "target": "<chartNodeId>", "title": "Quarterly revenue (revised)", "categories": ["Q1", "Q2"], "series": [{ "name": "Revenue", "values": [12, 22] }] }
]
```

- Chart types: `column`, `bar`, `line`, `pie`, `doughnut`, `area`, `scatter`, `combo`, the stacked and percent-stacked forms of column and bar, and the 3D forms. The full list is in `operations/chart.md`.
- A chart in Markdown: see the `compose` rules in `editing-and-batches.md`.
- `inspect` shows a chart as `[CH:column]`. Its node id is the `target` of `update`.
- Check a chart with a render (`visual-check.md`): the values are in the file, the picture is drawn by the renderer.
