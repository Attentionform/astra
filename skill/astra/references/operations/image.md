# Operation `image`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`, `replace`, `resize`, `reposition`, `setWrap`, `setCaption`, `delete`, `setAltText`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "image" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insert" \| "replace" \| "resize" \| "reposition" \| "setWrap" \| "setCaption" \| "delete" \| "setAltText" | yes |  |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `position` | "before" \| "after" | no |  |
| `target` | string (1 to 256 characters) | no |  |
| `id` | string (1 to 256 characters) | no | insert: an id of your own for the new paragraph. |
| `pageType` | "default" \| "first" \| "even" | no |  |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `fileData` | string (up to 20000000 characters) | no |  |
| `filePath` | string (1 to 1024 characters) | no |  |
| `sample` | "logo" | no | Instead of filePath or fileData: a sample logo, and the picture place 'logo' unless placeholder names another. |
| `placeholder` | true or object { name } | no | The words are a placeholder: true, or {"name"} for the name that fill takes (letters, digits, _). |
| `width` | integer (1 to 100000000) or string (up to 32 characters) | no | A number (EMU for a picture, twips for a table), "text" or "column" (the text column), "page", "50%" or "120mm". |
| `height` | integer (1 to 100000000) or string (up to 32 characters) | no | A picture's height: EMU, or "20mm". |
| `wrapMode` | "inline" \| "square" \| "tight" \| "through" \| "topAndBottom" \| "behindText" \| "inFrontOfText" | no |  |
| `x` | integer or string (up to 32 characters) | no | Floating picture: left, center, right, EMU or "20mm". |
| `y` | integer or string (up to 32 characters) | no | Floating picture: top, center, bottom, EMU or "20mm". |
| `relativeTo` | "page" \| "margin" | no | What x and y count from (default margin). |
| `captionText` | string (up to 5000 characters) | no |  |
| `label` | string (1 to 30 characters) | no | With captionText: numbers the caption with a field, citable by this name. A table caption that begins with Figure is counted with the figures. |
| `startAt` | integer (1 to 32767) | no | With label: the number this caption takes; the later captions count on from it. |
| `removeFields` | boolean | no | As in replace: allows a change that turns a field into plain text or takes it away. |
| `altText` | string (up to 5000 characters) | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- insert takes fileData (base64) or filePath (read from allowedDir, else the folder of the open document).
- width and height are EMU (914400 per inch, 12700 per point, 9525 per pixel at 96 dpi) or a length such as "20mm"; width also takes "text", "page" or a percentage. Give one and the other follows the aspect ratio.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

image_insert:

```json
{"action":"image","operation":"insert","anchor":"<nodeId>","filePath":"logo.png","width":2743200,"height":1828800,"altText":"Company logo"}
```

image_replace:

```json
{"action":"image","operation":"replace","target":"<imageNodeId>","filePath":"logo.png"}
```

image_resize:

```json
{"action":"image","operation":"resize","target":"<imageNodeId>","width":1828800,"height":1371600}
```

image_reposition:

```json
{"action":"image","operation":"reposition","target":"<imageNodeId>","x":"right","y":"top","relativeTo":"margin"}
```

image_setWrap:

```json
{"action":"image","operation":"setWrap","target":"<imageNodeId>","wrapMode":"topAndBottom"}
```

image_setCaption:

```json
{"action":"image","operation":"setCaption","target":"<imageNodeId>","captionText":"Figure 1: Layout"}
```

image_delete:

```json
{"action":"image","operation":"delete","target":"<imageNodeId>"}
```

image_setAltText:

```json
{"action":"image","operation":"setAltText","target":"<imageNodeId>","altText":"Company logo"}
```
