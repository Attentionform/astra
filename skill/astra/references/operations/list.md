# Operation `list`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `create`, `continue`, `changeLevel`, `remove`, `setMarker`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "list" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "create" \| "continue" \| "changeLevel" \| "remove" \| "setMarker" | yes | setMarker: the colour and size of the bullets or numbers of the list that target is in, for all its items (with level, of that level only). |
| `target` | string (1 to 256 characters) or array of string (1 to 100 items) | yes |  |
| `markerColor` | string (up to 32 characters) | no | create, setMarker: the colour of the bullets or numbers; 'auto' follows the text. With create the list is a list of its own. |
| `markerSize` | number (0 to 3276) or string | no | create, setMarker: their size, in half-points or as '12pt'. |
| `listType` | "bullet" \| "numbered" \| "outline" | no | outline: 1, 1.1, 1.1.1; a heading takes its heading level. |
| `previousNodeId` | string (1 to 256 characters) | no |  |
| `start` | integer (0 to 32767) or string (up to 60 characters) | no | create, numbered or outline: the number of the first item; the list does not go on from an earlier one. '3.2.1' gives a number for each level, from level 1. |
| `level` | integer (0 to 9) | no | List level, counting from 1 (1 is the top level, up to 9). changeLevel also takes 0 to take the paragraph out of the list. |
| `delta` | integer (-9 to 9) | no | changeLevel: move this many levels deeper (positive) or shallower (negative); below level 1 leaves the list. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- start is the number of the first item ("6.3" for a heading inside chapter 6). As in Word, that level starts there again after a new level above it.
- continue on a heading list puts a heading at its own heading level.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

list_create:

```json
{"action":"list","operation":"create","target":"<nodeId>","listType":"bullet"}
```

list_continue:

```json
{"action":"list","operation":"continue","target":"<nodeId>","previousNodeId":"<listNodeId>"}
```

list_changeLevel:

```json
{"action":"list","operation":"changeLevel","target":"<nodeId>","delta":1}
```

list_setMarker:

```json
{"action":"list","operation":"setMarker","target":"<nodeId>","markerColor":"000000","markerSize":"12pt"}
```

list_remove:

```json
{"action":"list","operation":"remove","target":"<nodeId>"}
```
