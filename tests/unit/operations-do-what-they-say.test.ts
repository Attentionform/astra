/**
 * An operation that reports success has done what it was asked, or says why not (W2, W3, W4, W8, W13): character styles, table borders, column
 * breaks and bookmark names.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { OperationEngine } from '../../packages/engine/src/operation-engine';
import { validateOperationsStrict } from '../../packages/engine/src/operation-schema';

type Op = Record<string, unknown>;

async function session(setup: Op[] = []) {
  const parser = DocxParser.createNewDocument('blank');
  const engine = new OperationEngine(await parser.getAST(), parser);
  const apply = (...operations: Op[]) => engine.executeBatch({ operations } as never);
  if (setup.length > 0) expect((await apply(...setup)).errors).toEqual([]);
  const part = (name = 'word/document.xml') => new AdmZip(parser.rezip()).readAsText(name);
  return { parser, engine, apply, part };
}

const para = (text: string, id = 'p'): Op => ({ action: 'insert', type: 'paragraph', anchor: 'end', text, id });
const table = (rows = [['a', 'b'], ['c', 'd']]): Op => ({ action: 'insert', type: 'table', anchor: 'end', rows });
const errorOf = (result: { errors: { error: string }[] }): string => result.errors[0]?.error ?? '';
/** The words of each run of the paragraph that has the style, as `style:text`. */
const styledRuns = (xml: string): string[] =>
  [...xml.matchAll(/<w:r>(?:(?!<\/w:r>).)*?<w:rStyle w:val="([^"]+)"\/>(?:(?!<\/w:r>).)*?<w:t[^>]*>([^<]*)<\/w:t>/gs)].map((m) => `${m[1]}:${m[2]}`);

describe('a character style', () => {
  it('goes on the text of the paragraph, not on the paragraph', async () => {
    const { apply, part } = await session([para('Ship by Friday')]);
    expect((await apply({ action: 'namedStyle', operation: 'apply', styleName: 'Strong', target: 'p' })).errors).toEqual([]);
    expect(styledRuns(part())).toEqual(['Strong:Ship by Friday']);
    expect(part()).not.toContain('<w:pStyle w:val="Strong"/>');
  });

  it('with match goes on those words only', async () => {
    const { apply, part } = await session([para('Ship by Friday, not by Monday')]);
    expect((await apply({ action: 'namedStyle', operation: 'apply', styleName: 'Strong', target: 'p', match: 'by', matchAll: true })).errors).toEqual([]);
    expect(styledRuns(part())).toEqual(['Strong:by', 'Strong:by']);
  });

  it('a paragraph style with match is refused', async () => {
    const { apply } = await session([para('Ship by Friday')]);
    expect(errorOf(await apply({ action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'p', match: 'Friday' }))).toMatch(/paragraph style.*match/i);
  });
});

describe('table borders', () => {
  const border = (extra: Op): Op => ({ action: 'table', operation: 'setBorder', target: 'table:1', ...extra });
  const tableBorders = (xml: string) => /<w:tblBorders>.*?<\/w:tblBorders>/s.exec(xml)![0];

  for (const [label, extra] of [['border none', { border: 'none' }], ['all with val none', { border: 'all', val: 'none' }], ['val nil', { val: 'nil' }]] as const) {
    it(`${label} removes every border`, async () => {
      const { apply, part } = await session([table()]);
      expect((await apply(border(extra))).errors).toEqual([]);
      expect(tableBorders(part())).not.toContain('w:val="single"');
      expect(tableBorders(part()).match(/w:val="nil"/g)).toHaveLength(6);
    });
  }

  it('a border that does not exist is refused', async () => {
    const { apply } = await session([table()]);
    expect(errorOf(await apply(border({ border: 'middle' })))).toMatch(/border.*all, none, top/i);
  });

  it('a row and a column borders that one cell only', async () => {
    const { apply, part } = await session([table()]);
    const before = tableBorders(part());
    expect((await apply(border({ rowIndex: 2, colIndex: 1, border: 'left', color: 'FF0000', sz: 24 }))).errors).toEqual([]);
    expect(tableBorders(part())).toBe(before);
    const cells = [...part().matchAll(/<w:tc>.*?<\/w:tc>/gs)].map((m) => m[0]);
    expect(cells.map((c) => c.includes('FF0000'))).toEqual([false, false, true, false]);
    expect(cells[2]).toMatch(/<w:tcBorders><w:left w:val="single" w:sz="24"/);
  });

  it('a row alone borders each cell of the row, and keeps the schema order', async () => {
    const { apply, part } = await session([table()]);
    await apply({ action: 'table', operation: 'setCellShading', target: 'table:1', rowIndex: 1, colIndex: 1, fill: 'EEEEEE' });
    expect((await apply(border({ rowIndex: 1, border: 'bottom', color: '00FF00' }))).errors).toEqual([]);
    const cells = [...part().matchAll(/<w:tc>.*?<\/w:tc>/gs)].map((m) => m[0]);
    expect(cells.map((c) => c.includes('00FF00'))).toEqual([true, true, false, false]);
    expect(cells[0].indexOf('<w:tcBorders>')).toBeLessThan(cells[0].indexOf('<w:shd'));
  });
});

describe('a column break', () => {
  const br = (breakType?: string): Op => ({ action: 'insert', type: 'pageBreak', anchor: 'end', ...(breakType ? { breakType } : {}) });

  it('is written as a column break, and a page break stays one', async () => {
    const { apply, part } = await session([para('a')]);
    expect((await apply(br('nextColumn'))).errors).toEqual([]);
    expect(part()).toContain('<w:br w:type="column"/>');
    await apply(br());
    expect(part()).toContain('<w:br w:type="page"/>');
  });

  it('a break type that a page break does not have is refused', async () => {
    const { apply } = await session([para('a')]);
    expect(errorOf(await apply(br('continuous')))).toMatch(/breakType.*nextColumn/);
  });
});

describe('a picture or chart insert with a target', () => {
  const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const picture: Op = { fileData: PNG, width: 914400, height: 914400, anchor: 'end' };
  const chart: Op = { action: 'chart', chartType: 'column', categories: ['a'], series: [{ name: 's', values: [1] }], anchor: 'end' };

  for (const [label, op] of [
    ['chart in a header', { ...chart, target: 'header' }],
    ['insert type chart in a header', { ...chart, action: 'insert', type: 'chart', target: 'header' }],
    ['image with a block id as target', { action: 'image', operation: 'insert', target: 'p', ...picture }],
  ] as const) {
    it(`${label} is refused and nothing is added`, async () => {
      const { apply, part } = await session([para('one')]);
      const before = part();
      expect(errorOf(await apply(op))).toMatch(/target/);
      expect(part()).toBe(before);
    });
  }

  for (const [label, kind, op] of [
    ['image in a header', 'header', { action: 'image', operation: 'insert', target: 'header', ...picture }],
    ['insert type image in a footer', 'footer', { action: 'insert', type: 'image', target: 'footer', ...picture }],
  ] as const) {
    it(`${label} goes there and not into the body`, async () => {
      const { apply, part } = await session([para('one')]);
      expect(errorOf(await apply(op))).toBe('');
      expect(part(`word/${kind}1.xml`)).toContain('<w:drawing>');
      expect(part()).not.toContain('<w:drawing>');
    });
  }

  it('target body is the body', async () => {
    const { apply, part } = await session();
    expect((await apply({ action: 'image', operation: 'insert', target: 'body', ...picture })).errors).toEqual([]);
    expect(part()).toContain('<w:drawing>');
  });
});

describe('insert table', () => {
  const insert = (extra: Op): Op => ({ action: 'insert', type: 'table', anchor: 'end', headers: ['a', 'b'], rows: [['c', 'd']], ...extra });
  const grid = (xml: string) => [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));

  it('takes the column widths it is given', async () => {
    const { apply, part } = await session();
    expect((await apply(insert({ widths: [3000, 1000] }))).errors).toEqual([]);
    expect(grid(part())).toEqual([3000, 1000]);
    expect(part()).toContain('<w:tblW w:w="4000" w:type="dxa"/>');
    expect((await apply(insert({ columnWidths: [1500, 2500] }))).errors).toEqual([]);
    expect(grid(part()).slice(2)).toEqual([1500, 2500]);
  });

  it('refuses widths that do not match the columns, and adds nothing', async () => {
    const { apply, part } = await session();
    const before = part();
    expect(errorOf(await apply(insert({ widths: [3000] })))).toMatch(/widths.*2/);
    expect(errorOf(await apply(insert({ widths: [3000, -1] })))).toMatch(/widths/);
    expect(part()).toBe(before);
  });

  it('takes a table style of the document, and lets the style draw the lines', async () => {
    const parser = DocxParser.createNewDocument('report');
    const engine = new OperationEngine(await parser.getAST(), parser);
    expect((await engine.executeBatch({ operations: [insert({ tableStyle: 'Astra Table Minimal' })] } as never)).errors).toEqual([]);
    const tables = new AdmZip(parser.rezip()).readAsText('word/document.xml').match(/<w:tbl>.*?<\/w:tbl>/gs)!;
    const added = tables[tables.length - 1];
    expect(added).toContain('<w:tblStyle w:val="AstraTableMinimal"/>');
    expect(added).not.toContain('<w:tblBorders>');
    expect(added).toContain('<w:tblLook ');
  });

  it('refuses a style that the document does not have, and one that is not a table style', async () => {
    const { apply, part } = await session();
    const before = part();
    expect(errorOf(await apply(insert({ tableStyle: 'Nope' })))).toMatch(/table style.*TableGrid/);
    expect(errorOf(await apply(insert({ tableStyle: 'Heading1' })))).toMatch(/table style/);
    expect(part()).toBe(before);
  });
});

describe('setTableAlignment', () => {
  it('takes an indent, flat or in params', async () => {
    const { apply, part } = await session([table()]);
    for (const extra of [{ indent: -1440 }, { params: { indent: -720 } }]) {
      expect(errorOf(await apply({ action: 'table', operation: 'setTableAlignment', target: 'table:1', ...extra }))).toBe('');
    }
    expect(part()).toContain('<w:tblInd w:w="-720" w:type="dxa"/>');
  });
});

describe('a bookmark name', () => {
  const mark = (target: string, name: string): Op => ({ action: 'bookmark', target, name });

  for (const [label, name] of [['a space', 'a b'], ['more than 40 characters', 'n'.repeat(41)], ['a dash', 'a-b']]) {
    it(`with ${label} is refused with the rule`, async () => {
      const { apply } = await session([para('one')]);
      expect(errorOf(await apply(mark('p', name)))).toMatch(/letters, digits and _.*40/);
    });
  }

  it('that starts with a digit or has letters of another alphabet is kept', async () => {
    const { apply, part } = await session([para('one', 'a'), para('two', 'b')]);
    expect((await apply(mark('a', '1test'), mark('b', 'Überschrift_2'))).errors).toEqual([]);
    expect(part()).toContain('w:name="1test"');
  });

  it('that the body already has is refused', async () => {
    const { apply } = await session([para('one', 'a'), para('two', 'b')]);
    await apply(mark('a', 'same'));
    expect(errorOf(await apply(mark('b', 'Same')))).toMatch(/already.*'same'/i);
  });

  it('that a header already has is refused', async () => {
    const { apply } = await session([
      para('one', 'a'),
      { action: 'headerFooter', operation: 'set', targetType: 'header', xmlContent: '<w:p><w:bookmarkStart w:id="50" w:name="top"/><w:r><w:t>h</w:t></w:r><w:bookmarkEnd w:id="50"/></w:p>' },
    ]);
    expect(errorOf(await apply(mark('a', 'top')))).toMatch(/already.*header/i);
  });
});

describe('through the checked batch that the command line, MCP and Document use', () => {
  const PNG_FREE: Op[] = [
    { action: 'table', operation: 'setBorder', target: 't_001', border: 'all', val: 'none' },
    { action: 'table', operation: 'setBorder', target: 't_001', rowIndex: 1, colIndex: 1, border: 'left' },
    { action: 'table', operation: 'setBorder', target: 't_001', row: 1, col: 2, params: { val: 'double' } },
    { action: 'namedStyle', operation: 'apply', styleName: 'Strong', target: 'p', match: 'a', matchAll: true },
    { action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a', 'b']], widths: [1000, 2000], tableStyle: 'TableGrid' },
  ];

  for (const op of PNG_FREE) {
    it(`takes ${JSON.stringify(op).slice(0, 110)}`, () => {
      expect(() => validateOperationsStrict([op])).not.toThrow();
    });
  }

  it('a border line that Word does not have is refused', async () => {
    const { apply } = await session([table()]);
    expect(errorOf(await apply({ action: 'table', operation: 'setBorder', target: 'table:1', val: 'solid' }))).toMatch(/line style/);
  });

  it('a page setup that sets nothing is refused', async () => {
    const { apply } = await session();
    for (const op of [{ action: 'pageSetup' }, { action: 'pageSetup', sectionIndex: 1 }, { action: 'pageSetup', params: {} }]) {
      expect(errorOf(await apply(op))).toMatch(/nothing to set/);
    }
  });
});
