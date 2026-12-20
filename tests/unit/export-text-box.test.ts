import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { convertAstToMarkdown } from '../../packages/engine/src/export/markdown';
import { convertAstToHtml } from '../../packages/engine/src/export/html';

const box = (inner: string) => `<w:txbxContent>${inner}</w:txbxContent>`;
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** A run that anchors a box, written as Word does: a drawing in mc:Choice and a VML copy in mc:Fallback. */
const anchor = (inner: string) =>
  `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml">` +
  `<mc:Choice Requires="wps"><w:drawing><wps:txbx>${box(inner)}</wps:txbx></w:drawing></mc:Choice>` +
  `<mc:Fallback><w:pict><v:textbox>${box(inner)}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;

async function load() {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const xml = zip.getEntry('word/document.xml')!.getData().toString('utf8');
  const body =
    `<w:p><w:r><w:t>holder words</w:t></w:r>${anchor(p('boxed first') + p('boxed second'))}</w:p>` +
    `<w:p>${anchor(p('box alone') + '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E=mc</m:t></m:r></m:oMath></w:p>')}</w:p>` +
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>cell words</w:t></w:r>${anchor(p('boxed in cell'))}</w:p></w:tc></w:tr></w:tbl>` +
    p('last words');
  zip.updateFile('word/document.xml', Buffer.from(xml.replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`)));
  const parser = new DocxParser(zip.toBuffer());
  return { parser, ast: await parser.getAST() };
}

describe('export of text boxes', () => {
  it.each([
    ['markdown', (ast: never, parser: never) => convertAstToMarkdown(ast, parser) as string],
    ['html', (ast: never) => convertAstToHtml(ast, 'doc') as string],
  ])('writes each box paragraph once in %s, after its holder', async (_name, convert) => {
    const { ast, parser } = await load();
    const out = convert(ast as never, parser as never);
    for (const words of ['boxed first', 'boxed second', 'box alone', 'E=mc', 'boxed in cell']) {
      expect(out.split(words).length - 1, words).toBe(1);
    }
    // Up to the table: the space after a table is the exporter's usual one.
    expect(out.slice(0, out.indexOf('cell words'))).not.toContain('\n\n\n');
    expect(out).not.toContain('<p class="paragraph"></p>');
    expect(out.indexOf('holder words')).toBeLessThan(out.indexOf('boxed first'));
    expect(out.indexOf('boxed second')).toBeLessThan(out.indexOf('box alone'));
    expect(out.indexOf('boxed in cell')).toBeLessThan(out.indexOf('last words'));
  });
});
