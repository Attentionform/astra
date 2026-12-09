/**
 * A long document for the table-of-contents page checks: a front-matter section numbered in lower-case roman
 * (title page, the table of contents, a foreword), a main section that restarts at 1, and an appendix section
 * numbered A, B, C. Every page has its printed number in the footer as `[PG <number>]`, which is what the tests read
 * back from the PDF to compare with the numbers of the table of contents.
 */
import { AdmZip, DocxParser, OperationEngine, createBlankDocxBuffer } from '@attentionform/astra-engine';

const FILLER = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '.repeat(7);
const p = (text: string, style?: string): string =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const sectionBreak = (fmt: string, start?: number): string =>
  `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rIdFtr1"/>${PAGE}<w:pgNumType w:fmt="${fmt}"${start ? ` w:start="${start}"` : ''}/></w:sectPr></w:pPr></w:p>`;

export interface TocDocOptions {
  chapters?: number;
  appendices?: number;
  /** Levels listed by the table of contents. */
  levels?: number;
}

export async function buildTocDocument(options: TocDocOptions = {}): Promise<Buffer> {
  const chapters = options.chapters ?? 10;
  const appendices = options.appendices ?? 3;
  let body = p('Annual Report', 'Title') + p('Prepared for the board') + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  body += p('Foreword', 'Heading1') + p(FILLER) + p(FILLER) + sectionBreak('lowerRoman', 1);
  for (let c = 1; c <= chapters; c++) {
    body += p(`Chapter ${c}`, 'Heading1');
    for (let i = 0; i < 9; i++) body += p(FILLER);
    body += p(`Chapter ${c} details`, 'Heading2');
    for (let i = 0; i < 4; i++) body += p(FILLER);
  }
  body += sectionBreak('decimal', 1);
  for (let a = 1; a <= appendices; a++) {
    body += p(`Appendix ${a}`, 'Heading1');
    for (let i = 0; i < 12; i++) body += p(FILLER);
  }
  const last = `<w:sectPr><w:footerReference w:type="default" r:id="rIdFtr1"/>${PAGE}<w:pgNumType w:fmt="upperLetter" w:start="1"/></w:sectPr>`;

  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  let doc = zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${body}${last}</w:body>`);
  if (!/xmlns:r=/.test(doc)) doc = doc.replace('<w:document ', '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  zip.updateFile('word/document.xml', Buffer.from(doc));
  const field = (instr: string, shown: string): string =>
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${shown}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  zip.addFile(
    'word/footer1.xml',
    Buffer.from(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">[PG </w:t></w:r>${field('PAGE', '1')}<w:r><w:t>]</w:t></w:r></w:p></w:ftr>`
    )
  );
  zip.updateFile(
    'word/_rels/document.xml.rels',
    Buffer.from(
      zip
        .readAsText('word/_rels/document.xml.rels')
        .replace('</Relationships>', '<Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>')
    )
  );
  zip.updateFile(
    '[Content_Types].xml',
    Buffer.from(zip.readAsText('[Content_Types].xml').replace('</Types>', '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'))
  );

  const parser = new DocxParser(zip.toBuffer());
  const ast = await parser.getAST();
  const subtitle = ast.sections[0].nodes.find((n) => n.metadata.text === 'Prepared for the board');
  const result = await new OperationEngine(ast, parser).executeBatch({
    operations: [{ action: 'field', operation: 'insertTOC', levels: options.levels ?? 2, anchor: subtitle!.id, position: 'after' }],
  } as never);
  if (!result.success) throw new Error(`insertTOC failed: ${JSON.stringify(result.errors)}`);
  return parser.rezip();
}

/** The `[PG n]` footers of a PDF's text, one per page, and the headings found on each page. */
export function pagesOf(pdfText: string): Array<{ label: string; lines: string[] }> {
  return pdfText
    .split('\f')
    .filter((page) => page.trim().length > 0)
    .map((page) => ({ label: /\[PG ([^\]]+)\]/.exec(page)?.[1] ?? '?', lines: page.split('\n').map((l) => l.trim()) }));
}
