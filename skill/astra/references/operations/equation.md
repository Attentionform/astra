# Operation `equation`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`, `replace`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "equation" | yes |  |
| `trackChanges` | boolean | no | Record this edit as a tracked change (true) or not (false), whatever the document setting is. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `operation` | "insert" \| "replace" | yes |  |
| `latex` | string (1 to 50000 characters) | yes |  |
| `anchor` | string (1 to 256 characters) | no | A node id, or 'start' / 'end' for the first / last block. |
| `position` | "before" \| "after" | no |  |
| `target` | string (1 to 256 characters) | no |  |
| `find` | string (1 to 50000 characters) | no | replace: the LaTeX of the formula to change, when the paragraph holds more than one. |
| `id` | string (1 to 256 characters) | no |  |
| `mode` | "auto" \| "latex" \| "plain" | no |  |
| `number` | string (1 to 20 characters) | no | insert: 'auto' numbers the equation; 'auto-sub' letters each line (3a, 3b); other text is its number (A.1). Default 'none'. |
| `label` | string (1 to 30 characters) | no | insert: a name to cite it by; letters, digits, _ - :. A labelled equation is numbered. |
| `numberSide` | "left" \| "right" | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |
| `params` | object | no |  |

## Notes

- A client `id` is accepted.
- mode "plain" keeps the text as written; "auto" and "latex" read it as LaTeX.
- LaTeX covers what papers use: \frac, \binom, \sqrt, sums, \left..\right and norms, matrices, cases, aligned, \underbrace, \mathbb, \mathcal, \mathbf. A construct with no Word form is refused by name.
- number: "auto" numbers the equation as a Word field, "auto-sub" letters the lines of an aligned block (3a, 3b), other text is the number as written (A.1). label names it for field insertRef and also numbers it. numberSide puts the number left or right (default).

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

equation_insert:

```json
{"action":"equation","operation":"insert","anchor":"<nodeId>","position":"after","latex":"E = mc^2"}
```

equation_replace:

```json
{"action":"equation","operation":"replace","target":"<equationNodeId>","latex":"a^2 + b^2 = c^2"}
```
