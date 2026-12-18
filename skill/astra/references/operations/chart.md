# Operation `chart`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`, `update`, `updateView3D`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "chart" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insert" \| "update" \| "updateView3D" | no |  |
| `target` | string (1 to 256 characters) | no |  |
| `chartType` | "column" \| "bar" \| "line" \| "pie" \| "doughnut" \| "area" \| "scatter" \| "combo" \| "columnStacked" \| "barStacked" \| "columnPercentStacked" \| "barPercentStacked" \| "bar3D" \| "line3D" \| "pie3D" \| "column3D" | no |  |
| `holeSize` | integer (1 to 90) | no | Doughnut hole, in percent of the diameter (1 to 90). |
| `removeTitle` | true | no | Update only. Removes the chart title and its text; not with title or titleFormat. |
| `allowRebuild` | boolean | no | Update only. Allows a data change to replace a workbook ASTra did not generate, or copy a shared one. Default false: refused. |
| `removeSeries` | array of string (1 to 500 characters) or integer (at least 1) (1 to 100 items) | no | Update only. Series to remove: exact name or one-based position. |
| `title` | string (up to 1000 characters) | no |  |
| `view3D` | object | no |  |
| `shape` | string (up to 32 characters) | no |  |
| `categories` | array of string (up to 500 characters) (up to 1000 items) | no |  |
| `series` | array of object { name, values, color, chartType, axis } (up to 100 items) | no |  |
| `style` | object { chartFont, bars, lines, chartArea, plotArea, titleFormat, series, legend, dataLabels, axes, trendline, floating } | no |  |
| `position` | "before" \| "after" | no |  |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `id` | string (1 to 256 characters) | no |  |
| `widthEmu` | number (up to 100000000) | no | Width in EMU (914400 per inch). |
| `heightEmu` | number (up to 100000000) | no | Height in EMU (914400 per inch). |
| `widthIn` | number | no | Inches, 0.1 to 22 (or widthEmu, not both). |
| `heightIn` | number | no | Inches, 0.1 to 22 (or heightEmu, not both). |
| `altText` | string (up to 5000 characters) | no | Alt text; update with "" clears it. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

chart_insert:

```json
{"action":"chart","operation":"insert","anchor":"<nodeId>","chartType":"column","title":"Quarterly revenue","categories":["Q1","Q2"],"series":[{"name":"Revenue","values":[10,20]}]}
```

chart_update:

```json
{"action":"chart","operation":"update","target":"<chartNodeId>","title":"Quarterly revenue (revised)","categories":["Q1","Q2"],"series":[{"name":"Revenue","values":[12,22]}]}
```

chart_updateView3D:

```json
{"action":"chart","operation":"updateView3D","target":"<chartNodeId>","view3D":{"rotX":15,"rotY":20}}
```
