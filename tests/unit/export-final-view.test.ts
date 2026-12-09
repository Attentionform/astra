import { describe, it, expect } from 'vitest';
import { DocxParser, convertAstToHtml, convertAstToMarkdown } from '@attentionform/astra-engine';
import { exportView } from '../../packages/engine/src/export/view';
import { makeDocx } from '../helpers/make-docx';

const STAMP = 'w:author="Eli" w:date="2026-01-01T00:00:00Z"';
const plain = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const removed = (text: string): string =>
  `<w:p><w:pPr><w:rPr><w:del w:id="11" ${STAMP}/></w:rPr></w:pPr><w:del w:id="12" ${STAMP}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`;
const added = (text: string): string =>
  `<w:p><w:pPr><w:rPr><w:ins w:id="13" ${STAMP}/></w:rPr></w:pPr><w:ins w:id="14" ${STAMP}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const goneCell = (text: string, id: number): string =>
  cell(`<w:p><w:pPr><w:rPr><w:del w:id="${id}" ${STAMP}/></w:rPr></w:pPr><w:del w:id="${id + 1}" ${STAMP}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`);
const newCell = (text: string, id: number): string => cell(`<w:p><w:pPr><w:rPr><w:ins w:id="${id}" ${STAMP}/></w:rPr></w:pPr><w:ins w:id="${id + 1}" ${STAMP}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`);

const BODY =
  plain('Intro') + removed('Old clause') + added('New clause') +
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
  `<w:tr>${cell(plain('Item'))}${cell(plain('Cost'))}</w:tr>` +
  `<w:tr><w:trPr><w:del w:id="31" ${STAMP}/></w:trPr>${goneCell('Travel', 41)}${goneCell('300', 43)}</w:tr>` +
  `<w:tr><w:trPr><w:ins w:id="32" ${STAMP}/></w:trPr>${newCell('Hotel', 51)}${newCell('450', 53)}</w:tr>` +
  `</w:tbl>`;

async function render(view?: 'final' | 'original'): Promise<{ md: string; html: string }> {
  const parser = new DocxParser(makeDocx({ body: BODY }));
  const ast = await parser.getAST();
  const shown = await exportView(parser, ast, view);
  return { md: convertAstToMarkdown(shown.ast, shown.parser, { imageMode: 'embed' }), html: convertAstToHtml(shown.ast, 'T', shown.parser) };
}

describe('export shows the final view by default and the original on request', () => {
  it('final view: deleted text and deleted rows are gone, inserted text and rows stay, no empty row is left', async () => {
    for (const out of [await render(), await render('final')]) {
      for (const text of [out.md, out.html]) {
        expect(text).toContain('New clause');
        expect(text).toContain('Hotel');
        expect(text).not.toContain('Old clause');
        expect(text).not.toContain('Travel');
      }
      const rows = out.md.split('\n').filter((l) => l.startsWith('|'));
      expect(rows).toHaveLength(3); // header, separator, Hotel row
      expect(out.html.match(/<tr>/g)).toHaveLength(2);
    }
  });

  it('original view: deleted text and rows come back, inserted ones are gone', async () => {
    const out = await render('original');
    for (const text of [out.md, out.html]) {
      expect(text).toContain('Old clause');
      expect(text).toContain('Travel');
      expect(text).not.toContain('New clause');
      expect(text).not.toContain('Hotel');
    }
  });

  it('the open document keeps its tracked changes', async () => {
    const parser = new DocxParser(makeDocx({ body: BODY }));
    const ast = await parser.getAST();
    await exportView(parser, ast, 'final');
    expect(new TextDecoder().decode(parser.rezip().subarray(0, 2))).toBe('PK');
    expect(parser.getZipAdapter().readText('word/document.xml')).toContain('Old clause');
  });

  it('a document without tracked changes is used as it is', async () => {
    const parser = new DocxParser(makeDocx({ body: plain('Plain') }));
    const ast = await parser.getAST();
    const shown = await exportView(parser, ast, 'final');
    expect(shown.parser).toBe(parser);
    expect(shown.ast).toBe(ast);
  });
});
