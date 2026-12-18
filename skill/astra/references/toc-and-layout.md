# Table of contents, sections, headers and page setup

## Table of contents

```json
[
  { "action": "field", "operation": "insertTOC", "anchor": "3F2A9C10", "position": "after", "title": "Contents", "levels": 3 },
  { "action": "field", "operation": "updateFields" }
]
```

- The table lists headings by their style (`Heading1` to `Heading9`, `Title`). Add or change the headings first, then update the fields.
- Page numbers inside a table of contents are estimates in the file. A render with LibreOffice fills in the real ones (`visual-check.md`). `--require-verified-toc` on `astra export` (MCP `requireVerifiedToc`) refuses output whose numbers are not verified.
- A block cannot be inserted into the middle of a table of contents. Insert before or after it.

## Page setup

```json
[{ "action": "pageSetup", "orientation": "landscape", "paperSize": "A4", "margins": "20mm" }]
```

`paperSize` is a name (`A4`, `Letter`) or a size such as `148x210mm`. `margins` is one length such as `20mm` or `0.75in`.

## Sections

A section is a run of pages with its own page setup, columns, header and footer. Sections count from 1.

```json
[
  { "action": "insert", "type": "sectionBreak", "anchor": "3F2A9C10", "position": "after", "breakType": "nextPage" },
  { "action": "section", "operation": "setColumns", "target": "7B41D2E5", "columns": 2, "spacing": 720 },
  { "action": "pageSetup", "target": "7B41D2E5", "orientation": "landscape" }
]
```

`target` can be the id of any block in the section, so you do not have to count sections.

## Headers, footers and page numbers

```json
[
  { "action": "headerFooter", "operation": "set", "targetType": "footer", "text": "Confidential", "alignment": "center" },
  { "action": "field", "operation": "insertPageNumber", "target": "footer" }
]
```

Without `sectionIndex`, `headerFooter` writes every section except a full-bleed cover (`pageType:"first"` is section 1). Give `sectionIndex` to change one section.

`headerFooter` text accepts the tokens `{title}`, `{page}`, `{pages}` and `{date}`, and tabs for left, centre and right (`{title}\t\t{page}`). `{pages}` is the number of the last page of the numbering it stands in, so after `pageNumberStart: 4` a two-page document reads "Page 4 of 5". `pageType` is `default`, `first` or `even`.

A cover page for a document that has none: `{"action":"coverPage","template":"report","title":"…","subtitle":"…","client":"…","author":"…","date":"…"}` (`template` is `report` or `proposal`; only `title` is needed; what is left out stays a place for `fill`). A document made from the report or proposal template has a cover already: fill its places. A cover that fills the paper (a table with `width:"page"` at the top): `{"action":"pageSetup","sectionIndex":1,"bleed":true}` (it refuses a section whose header or footer has words in it; name the cover section). Page numbers that start again (front matter, then body): `{"action":"pageSetup","sectionIndex":2,"pageNumberStart":1}` (`"continue"` undoes it). `{pages}` then counts the pages of the numbering it is in; `numberFormat` on `headerFooter` gives roman numbers.

## Design of a paragraph

`style` also takes `fill` (background colour or `"none"`), `caps`, `smallCaps`, `letterSpacing` (twips or `"1pt"`), `tabStops` (`[{"position":"432pt","align":"right","leader":"dot"}]`, replaces the paragraph's own) and `borderTop`…`borderBox`.

Every colour field also takes `primary`, `secondary`, `accent`, `neutral-dark` and `neutral-light`: the colours of the style guide in use (the built-in default's without one).

`image` with `x`, `y` places a floating picture: `left`, `center`, `right` / `top`, `center`, `bottom`, a number of EMU, or a length such as `"20mm"`, counted from inside the margins (`relativeTo:"page"` for the paper). On insert or `reposition`; an inline picture becomes `square` unless `wrapMode` says otherwise. A side or corner of the page: `{"action":"image","operation":"reposition","target":"<id>","x":"right","y":"top","relativeTo":"page"}`.

Sizes that follow the page: `width` on a new table, `setTableWidth` and `image` takes `"text"`, `"page"`, `"50%"` or `"120mm"`; `"page"` runs a table from paper edge to paper edge (a band). Table `widths` may be shares (`["30%","70%"]`), a table takes `indent`, and `style` indents take `"10%"` or `"margin"` (in a band, `indentLeft:"margin"` lines the text up with the body).

A table or picture in a header or footer: `insert` (`type:"table"` or `"image"`) or `image` with `target:"header"`/`"footer"`, `pageType`, `sectionIndex`. It goes after what is there (no `anchor`); a later `headerFooter` `set` replaces it. Its tables are `header:table:1` / `header.first:table:1` (cells `:r1c2`) for `table`, `style`, `replace`.

## Other layout operations

`pageBorder`, `watermark`, `list` (`create`, `continue`, `changeLevel`, `remove`, `setMarker`), `insert` with `type: "pageBreak"`. Fields: `operations/<action>.md`. To change the colour or size of bullets and numbers, use `list` `setMarker` with `markerColor` and `markerSize`: a `style` or `namedStyle` change formats the words, not the markers.

## The layout of a printed paper, without text boxes

- **Columns from here on:** `insert` `type: "sectionBreak"` with `breakType: "continuous"` and `columns: 2`; `columns: 1` goes back.
- **A box around a prompt or a theorem:** `style` each of its paragraphs with the same `borderBox` and `fill`; Word draws neighbours with the same border as one box.
- **The end mark of a proof:** end the text with a tab and `□`, and give the paragraph `tabStops: [{ "position": <text width>, "align": "right" }]`.
- **Pictures side by side with sub-captions:** `insert` a table with `borders: "none"`, the sub-captions in its second row, then `image` `insert` with `anchor` `"<id>:r1c1"`, and `table` `setCaption` with `captionText: "Figure: …"` and a `label`.
- **A reference list:** `style` with `indentLeft` and `indentHanging` of the same value.
- **Links in the colour of the text, without a line:** `namedStyle` `modify` `Hyperlink` with `color` and `underline: false` before the links are written.

