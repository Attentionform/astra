# Rebuild a document from a PDF

For the task "make this PDF as a Word file again": a paper, a report, a form. The result is an editable document, not a picture of the pages.

## 1. Read the PDF

- `pdftoppm -r 100 -png file.pdf page` gives one image per page. Read the images: they show what the page looks like.
- `pdftotext -layout file.pdf -` gives the words. `pdftotext -bbox-layout file.pdf out.html` gives where each line stands, in points from the top left corner: take margins, column width, gaps and indents from it instead of guessing.
- `pdfinfo file.pdf` gives the paper size and `pdffonts file.pdf` the fonts. A paper set in Times or Computer Modern is closest in Times New Roman with Cambria Math.

If these tools are missing, work from page images and say that the measurements are estimates.

## 2. Write the text as Markdown

Write headings, paragraphs, lists, tables, footnotes, `\(…\)` and `$$…$$` formulas in one Markdown file, then `astra create out.docx --from-md body.md` or `compose_document`. `{#eq:loss}` after a formula numbers it and `@eq:loss` cites it (`astra help field`). Give a picture its width from the page: `![alt](fig.png){width=3.25in}`. Write all of the text that cites a label in the same Markdown file as the label.

Use Markdown for running text. The `text` of an `insert` or `replace` operation is literal unless the operation has `"markdown": true`: without it, `**bold**` and `\(x\)` are written as typed.

## 3. Set the look with operations

- Page: `pageSetup` with `paperSize`, `margins`, and `hyphenation: true` for justified text.
- Body and headings: `namedStyle` `modify` `Normal`, `Heading1`, … with `fontFamily`, `fontSize`, `lineSpacing` (`"12pt"` is a fixed height) and `alignment`.
- Columns: `insert` `sectionBreak` with `breakType: "continuous"` and `columns`.
- Tables: `tableStyle: "Booktabs"`, and cell targets such as `t:r1` or `t:c2` for one row or column (`references/tables-and-charts.md`).
- Author notes: `footnote` with `mark`. Numbers on equations: `equation` with `number`. Captions with a `label`, so that they can be cited.
- Boxes, proof marks, pictures side by side, reference lists and link colour: `references/toc-and-layout.md`.

Put the operations in one file and run them with `astra batch`, so the whole rebuild can be run again after a change.

## 4. Compare page by page

Render with `astra visual out.docx --page 1 --out p1.png` and compare with the PDF page. Judge in Microsoft Word where it is installed (`--renderer word`). LibreOffice differs from Word in ways that are not faults of the file:

- it leaves out some symbols, such as `✓`, in fonts that lack them;
- it draws formulas in a line larger;
- it prints a footnote mark of your own twice before every note after the first;
- it shows chapter equation numbers as the chapter's name instead of its number.

Say what still differs. Page breaks rarely match exactly, because the fonts and the line breaking differ from the program that made the PDF.
