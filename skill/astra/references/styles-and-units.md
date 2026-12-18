# Style guides, units and colours

## Units

| Where | Unit |
|---|---|
| `fontSize`, `sz` (bare number) | half-points: `24` is 12 pt. A string such as `"12pt"` is points. |
| Paragraph spacing and indents (`spacingBefore`, `indentLeft`, `lineSpacing`) | twips: 1/20 point, `1440` is one inch. `lineSpacing` `240` is single. |
| Table widths and row heights | twips, unless the field has a unit in its name (`heightIn`, `widthPercent`) |
| Image `width`, `height`, chart `widthEmu`, `heightEmu` | EMU: `914400` is one inch. Charts also take `widthIn` and `heightIn`. |
| `pageSetup` `margins`, `paperSize` | a length with a unit: `20mm`, `0.75in` |
| Colours | six hex digits, with or without `#`, or one of the basic names |

`inspect` shows `[SZ:28]` for a 14 pt run (half-points).

## Named styles

Table styles work the same way: `create` with `kind: "table"` takes `properties` for the text, `tableBorders` (`top`, `bottom`, `insideH`, `insideV`, `left`, `right`), `headerRow` (`bold`, `color`, `fill`, `borderBottom`) and `bandFill`; `apply` with a table id as `target` puts it on the table. `Booktabs` is built in.

Apply a style of the document with `namedStyle`:

```json
[{ "action": "namedStyle", "operation": "apply", "styleName": "Heading1", "target": "3F2A9C10" }]
```

Make a style, or change one, with `create` and `modify`. A company look is a set of styles that paragraphs and words then name, so one change restyles every place that uses it. The formatting goes in `properties`, with the keys of `style` (`bold`, `color`, `fontSize`, `fontFamily`, `alignment`, `spacingBefore`, `indentLeft`, `borderBottom`, `fill`, `tabStops`, `keepWithNext`):

```json
[
  { "action": "namedStyle", "operation": "create", "styleName": "Pull Quote", "basedOn": "Normal", "properties": { "italic": true, "color": "7A1F3D", "fontSize": "14pt", "alignment": "center", "indentLeft": "36pt" } },
  { "action": "namedStyle", "operation": "create", "styleName": "Brand Name", "kind": "character", "properties": { "bold": true, "color": "1F3D7A" } },
  { "action": "namedStyle", "operation": "modify", "styleName": "Heading 1", "properties": { "color": "112233" } }
]
```

`kind` is `paragraph` (the default) or `character`; a character style takes the run keys only and goes on words with `apply` and `match`. `basedOn` names the style it builds on (`Normal` by default) and `next` the style that follows when a person presses Enter. A name that is taken is refused: use `modify` for it. Indents in a style are lengths, not shares of the page, because a style has no page.

A heading is only a heading to the outline and to a table of contents when its style id says so (`Heading1` to `Heading9`, `Title`, `Subtitle`).

## Style guides

A style guide gives tables, callouts, code blocks and charts a house look. Bundled guides: `corporate`, `legal`, `technical` and `default` (the built-in one, which a document gets when it is given none). A guide can also be a `.md` file.

- CLI: `--style-guide <name|path>` on `create`, `import`, `compose`, `batch` and `validate`.
- MCP: `styleGuide` on `new_document`, `compose_document` and `execute_batch`.
- An explicit field in an operation wins over the guide, and the guide wins over the built-in look.
- `validate` with a guide lists the places where the document differs from it.
- Guide notes (a bad colour, an unknown key) come back as `styleWarnings`.

`astra guide init brand.md` writes a guide file with every key, each explained in a comment. Edit it and check it with `astra guide show brand.md`.
