# Visual check

Render a page to an image to see what the reader sees. Use it after a layout change, a table, a chart or a table of contents. A render needs LibreOffice, or Word on Windows.

| Job | MCP | Command line |
|---|---|---|
| One page as an image | `visual_inspect` `withVisual: true`, `pages: [2]` | `astra visual <file> --page 2 --out page2.png` |
| The text outline with the image | `inspect_document` | `astra inspect <file> --visual --page 2` |
| A PDF | `export_document` `format: "pdf"` | `astra export <file> --format pdf --out report.pdf` |

Options for page images, MCP and command line: `--format png|jpeg`, `--dpi <72-300>`, `--jpeg-quality <1-100>`, `--renderer auto|word|libreoffice`, `--show-markup` (draws tracked changes and comments).

```bash
astra visual report.docx --page 3 --out page3.png --dpi 110
```

- `astra visual` needs `--out`. `astra inspect --visual`, and `visual_inspect` without `outputDir`, write the image to a temporary folder; the reply names the file.
- A pagination mismatch warning means the renderer and ASTra's page map count differently. The image shows the renderer's pages; open the file in Word to know Word's.
- The image is of the saved file. Save (or run the batch) before you render.
- Page numbers in a table of contents are right only after a LibreOffice render fills them in. `toc.status` in the reply says `verified` or why not.
- A render with `--show-markup` shows author names, deleted text and comments. Do not share it by accident.
- A page past the end gives the last page. The reply says which page it drew and how many there are.
