# Operation `pageSetup`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "pageSetup" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `params` | object { orientation, paperSize, margins, gutterPosition, mirrorMargins, hyphenation, columns, pageNumberStart, sectionIndex, target, fitMedia, bleed, trackChanges, author, date } | no |  |
| `orientation` | "portrait" \| "landscape" | no |  |
| `paperSize` | string or object { width, height } | no |  |
| `margins` | any or object { top, bottom, left, right, header, footer, gutter } | no |  |
| `gutterPosition` | "left" \| "top" | no |  |
| `mirrorMargins` | boolean | no |  |
| `hyphenation` | boolean | no | Break long words at line ends, in the whole document. |
| `columns` | integer (1 to 12) | no | Number of columns (1 to 12). |
| `pageNumberStart` | integer (0 to 32767) or "continue" | no | The section's first page number; {pages} counts from here. |
| `sectionIndex` | integer (at least 1) | no | Section number, counting from 1 (1 is the first section). |
| `target` | string (1 to 256 characters) | no |  |
| `fitMedia` | boolean | no |  |
| `bleed` | true | no | The section reaches every edge of the paper, for a cover: all margins are 0 and the section keeps no room for a header or footer, in Word too. Not with margins. |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- paperSize is A4, Letter, Legal, A3, A5, B5, a size such as "148x210mm", or {width,height}. margins is "25mm" or {top,bottom,left,right,header,footer,gutter}.
- Lengths are in twips or a string with a unit ("25mm", "1in"). sectionIndex counts from 1, or target is a paragraph id in the section; leave both out for all sections.
- pageNumberStart is a section's first page number, or 'continue'; it needs sectionIndex or target when there are several sections.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

pageSetup:

```json
{"action":"pageSetup","orientation":"landscape","paperSize":"A4","margins":"20mm"}
```
