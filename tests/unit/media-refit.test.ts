import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';
import { inlinePicture, makeDocx } from '../helpers/make-docx';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const EMU = 914400;

async function withMedia() {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const r = await engine.executeBatch({
    operations: [
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Intro' },
      { action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: PNG, width: 6 * EMU, height: 3 * EMU, id: 'wide' },
      { action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: PNG, width: 1 * EMU, height: 1 * EMU, id: 'small' },
      { action: 'chart', operation: 'insert', anchor: 'end', chartType: 'column', categories: ['Q1', 'Q2'], series: [{ name: 'A', values: [1, 2] }], widthIn: 6, heightIn: 2.6, id: 'chart1' },
    ],
  } as never);
  expect(r.success, JSON.stringify(r.errors)).toBe(true);
  return { parser, ast, engine };
}
type S = Awaited<ReturnType<typeof withMedia>>;
const extents = (s: S): number[][] =>
  Array.from(s.parser.getDocumentDom().getElementsByTagName('wp:inline')).map((el) => {
    const e = el.getElementsByTagName('wp:extent')[0];
    return [Number(e.getAttribute('cx')), Number(e.getAttribute('cy'))];
  });
const picExtents = (s: S): number[][] =>
  Array.from(s.parser.getDocumentDom().getElementsByTagName('pic:spPr')).map((el) => {
    const e = el.getElementsByTagName('a:ext')[0];
    return [Number(e.getAttribute('cx')), Number(e.getAttribute('cy'))];
  });
const run = (s: S, op: Record<string, unknown>) => s.engine.executeBatch({ operations: [op] } as never);
const inches = (n: number) => n / EMU;

describe('pictures and charts follow a layout change', () => {
  it('two columns shrink what is wider than a column, keep the proportions, never enlarge, and say so', async () => {
    const s = await withMedia();
    const before = extents(s);
    expect(before.map(([w]) => inches(w))).toEqual([6, 1, 6]);
    const r = await run(s, { action: 'section', operation: 'setColumns', columns: 2, spacing: 720 });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const after = extents(s);
    const column = (6.5 - 0.5) / 2;
    expect(inches(after[0][0])).toBeCloseTo(column, 2);
    expect(after[0][1] / after[0][0]).toBeCloseTo(0.5, 2);
    expect(after[1]).toEqual(before[1]);
    expect(inches(after[2][0])).toBeCloseTo(column, 2);
    expect(after[2][1] / after[2][0]).toBeCloseTo(2.6 / 6, 2);
    expect(picExtents(s)[0]).toEqual(after[0]);
    expect(r.warnings.filter((w) => /Resized/.test(w))).toHaveLength(2);
  });

  it('wider margins shrink them too', async () => {
    const s = await withMedia();
    const r = await run(s, { action: 'pageSetup', margins: { left: '2in', right: '2in' } });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(extents(s).map(([w]) => inches(w))).toEqual([4.5, 1, 4.5]);
    expect(r.warnings.some((w) => /Resized/.test(w))).toBe(true);
  });

  it('fitMedia:false leaves them alone', async () => {
    const s = await withMedia();
    const before = extents(s);
    const r = await run(s, { action: 'section', operation: 'setColumns', columns: 2, fitMedia: false });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(extents(s)).toEqual(before);
  });

  it('a page that gets larger does not enlarge anything', async () => {
    const s = await withMedia();
    const before = extents(s);
    await run(s, { action: 'pageSetup', paperSize: 'A3' });
    expect(extents(s)).toEqual(before);
  });

  it('a picture wider than its table cell is made to fit the cell', async () => {
    const parser = new DocxParser(makeDocx({
      logo: true,
      body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2880"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2880" w:type="dxa"/></w:tcPr><w:p><w:r>${inlinePicture(1).replace('cx="457200" cy="457200"', 'cx="3657600" cy="1828800"').replace('a:ext cx="457200" cy="457200"', 'a:ext cx="3657600" cy="1828800"')}</w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>`,
    }));
    const ast = await parser.getAST();
    const r = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'pageSetup', margins: { left: '1.1in' } }] } as never);
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const e = parser.getDocumentDom().getElementsByTagName('wp:extent')[0];
    // The cell is 2 in wide with 0.15 in of margin: 1.85 in of room, and 4 x 2 in was too big.
    expect(Number(e.getAttribute('cx')) / EMU).toBeCloseTo(1.85, 2);
    expect(Number(e.getAttribute('cy')) / Number(e.getAttribute('cx'))).toBeCloseTo(0.5, 2);
    expect(r.warnings.join(' ')).toContain('table cell');
  });
});

