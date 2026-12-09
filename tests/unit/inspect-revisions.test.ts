import { describe, it, expect } from 'vitest';
import { DocxParser, ToonGenerator } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const STAMP = 'w:author="Eli" w:date="2026-01-01T00:00:00Z"';
const plain = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const removedParagraph = (text: string): string =>
  `<w:p><w:pPr><w:rPr><w:del w:id="11" ${STAMP}/></w:rPr></w:pPr><w:del w:id="12" ${STAMP}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`;
const addedParagraph = (text: string): string =>
  `<w:p><w:pPr><w:rPr><w:ins w:id="13" ${STAMP}/></w:rPr></w:pPr><w:ins w:id="14" ${STAMP}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
const row = (cells: string[], mark = ''): string => `<w:tr>${mark ? `<w:trPr>${mark}</w:trPr>` : ''}${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr>`;
const deletedCell = (text: string): string => `<w:p><w:pPr><w:rPr><w:del w:id="21" ${STAMP}/></w:rPr></w:pPr><w:del w:id="22" ${STAMP}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`;
const insertedCell = (text: string): string => `<w:p><w:ins w:id="23" ${STAMP}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;

async function inspect(body: string): Promise<Array<{ text: string; flags: string; path: string; header: string; style: string }>> {
  const parser = new DocxParser(makeDocx({ body, styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>' }));
  const ast = await parser.getAST();
  return new ToonGenerator().generateToon(ast).rows;
}

describe('inspect shows what a tracked change did', () => {
  it('marks a deleted paragraph and an inserted paragraph, and shows the deleted text', async () => {
    const rows = await inspect(plain('kept') + removedParagraph('old clause') + addedParagraph('new clause'));
    expect(rows[0].flags).not.toMatch(/DEL|INS/);
    expect(rows[1].flags).toContain('[DEL]');
    expect(rows[1].text).toBe('old clause');
    expect(rows[2].flags).toContain('[INS]');
    expect(rows[2].text).toBe('new clause');
  });

  it('marks a deleted row, an inserted row and a deleted cell in a table', async () => {
    const table =
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
      row([plain('A1'), plain('B1')]) +
      row([deletedCell('Travel'), deletedCell('300')], `<w:del w:id="31" ${STAMP}/>`) +
      row([insertedCell('Hotel'), insertedCell('450')], `<w:ins w:id="32" ${STAMP}/>`) +
      `</w:tbl>`;
    const [grid] = await inspect(table);
    expect(grid.text).toContain('r1c1 A1 | r1c2 B1');
    expect(grid.text).toContain('[del] r2c1 Travel | r2c2 300');
    expect(grid.text).toContain('[ins] r3c1 Hotel | r3c2 450');
    expect(grid.text).not.toMatch(/ ; r2c1 \| /);
  });
});

describe('the path of a row is the chain of headings above it', () => {
  it('is Root before the first heading, then the headings above it, also in a single-section file', async () => {
    const rows = await inspect(
      plain('Preface') +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Terms</w:t></w:r></w:p>` +
        plain('under terms') +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Payment</w:t></w:r></w:p>` +
        plain('under payment') +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Schedule</w:t></w:r></w:p>` +
        plain('under schedule'),
    );
    expect(rows.map((r) => r.path)).toEqual(['Root', 'Root', 'Terms', 'Terms', 'Terms > Payment', 'Root', 'Schedule']);
    expect(rows.map((r) => r.header)).toEqual(['', '', 'Terms', 'Terms', 'Payment', '', 'Schedule']);
  });
});
