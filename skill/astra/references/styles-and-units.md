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

Apply a style of the document with `namedStyle`:

```json
[{ "action": "namedStyle", "operation": "apply", "styleName": "Heading1", "target": "3F2A9C10" }]
```

A heading is only a heading to the outline and to a table of contents when its style id says so (`Heading1` to `Heading9`, `Title`, `Subtitle`).

## Style guides

A style guide gives tables, callouts, code blocks and charts a house look. Bundled guides: `corporate`, `legal`, `technical` and `default` (the built-in one, which a document gets when it is given none). A guide can also be a `.md` file.

- CLI: `--style-guide <name|path>` on `create`, `import`, `compose`, `batch` and `validate`.
- MCP: `styleGuide` on `new_document`, `compose_document` and `execute_batch`.
- An explicit field in an operation wins over the guide, and the guide wins over the built-in look.
- `validate` with a guide lists the places where the document differs from it.
- Guide notes (a bad colour, an unknown key) come back as `styleWarnings`.

For the layout of a guide file, see the style guide section of the ASTra CLI guide (`docs/cli-guide.md`, "Style Guides").
