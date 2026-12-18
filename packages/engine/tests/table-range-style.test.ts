import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const style = (target: string, extra: Record<string, unknown>) => ({ action: 'style', target, ...extra }) as never;

async function table(): Promise<Document> {
  const doc = await Document.create();
  await doc.compose('| Model [1] | A | B |\n|---|---|---|\n| one [2] | 1.0 | 2.0 |\n| two [13] | 3.0 | 4.0 |\n');
  return doc;
}

/** The text of each run that is bold, by cell, leaving out the header row, which is bold already. */
async function bold(doc: Document): Promise<string[]> {
  const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
  const rows = xml.match(/<w:tr[ >].*?<\/w:tr>/g)!.slice(1);
  return rows.flatMap((row) => Array.from(row.matchAll(/<w:r>(?:(?!<\/w:r>).)*?<w:b\/>(?:(?!<\/w:r>).)*?<w:t[^>]*>([^<]*)<\/w:t><\/w:r>/g), (m) => m[1]));
}

describe('style on a row, a column or a block of cells', () => {
  it.each([
    ['table:1:r2', ['one [2]', '1.0', '2.0']],
    ['table:1:c2', ['1.0', '3.0']],
    ['table:1:r2c2-r3c3', ['1.0', '2.0', '3.0', '4.0']],
  ])('%s', async (target, expected) => {
    const doc = await table();
    await doc.batch([style(target, { bold: true })]);
    expect(await bold(doc)).toEqual(expected);
  });

  it('matches the words in every cell of a table, also by a regular expression', async () => {
    const doc = await table();
    await doc.batch([style('table:1', { match: '\\[\\d+\\]', regex: true, matchAll: true, bold: true })]);
    expect(await bold(doc)).toEqual(['[2]', '[13]']);
  });

  it('styles the first occurrence only without matchAll, and refuses what is not there', async () => {
    const doc = await table();
    await doc.batch([style('table:1:c2', { match: '.0', bold: true })]);
    expect(await bold(doc)).toEqual(['.0']);
    await expect(doc.batch([style('table:1', { match: 'absent', bold: true })])).rejects.toThrow(/not found/);
    await expect(doc.batch([style('table:1:c9', { bold: true })])).rejects.toThrow(/lies outside the table/);
    await expect(doc.batch([style('table:1', { match: '(', regex: true, bold: true })])).rejects.toThrow(/not a valid regular expression/);
  });

  it('stops a regular expression that does not finish', async () => {
    const doc = await Document.create();
    await doc.compose(`| ${'a'.repeat(60)}b |\n|---|\n| x |\n`);
    await expect(doc.batch([style('table:1', { match: '^(a+)+$', regex: true, bold: true })])).rejects.toThrow(/took too long/);
  });
});

describe('cell operations on a row, a column or a block', () => {
  const shaded = async (operation: Record<string, unknown>): Promise<number> => {
    const doc = await table();
    await doc.batch([{ action: 'table', operation: 'setCellShading', fill: 'ABCDEF', ...operation } as never]);
    return new AdmZip(await doc.toBuffer()).readAsText('word/document.xml').split('w:fill="ABCDEF"').length - 1;
  };

  it('shades every cell the target or the single index names', async () => {
    expect(await shaded({ target: 'table:1:r2' })).toBe(3);
    expect(await shaded({ target: 'table:1:c3' })).toBe(3);
    expect(await shaded({ target: 'table:1:r2c1-r3c2' })).toBe(4);
    expect(await shaded({ target: 'table:1', rowIndex: 2 })).toBe(3);
  });

  it('refuses a range where the operation cannot take one', async () => {
    const doc = await table();
    await expect(doc.batch([{ action: 'table', operation: 'deleteRow', target: 'table:1:r2' } as never])).rejects.toThrow(/does not take a row, column or block/);
  });
});

describe('a table in a section with two columns', () => {
  it.each(['column', 'text', '50%'])('takes width %s from one column', async (width) => {
    const doc = await table();
    await doc.batch([{ action: 'section', operation: 'setColumns', columns: 2 } as never]);
    await doc.batch([{ action: 'table', operation: 'setTableWidth', target: 'table:1', width } as never]);
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const grid = Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), (m) => Number(m[1])).reduce((a, b) => a + b, 0);
    // Letter with 1 in margins and 0.5 in between: one column is 4320 twips.
    expect(grid).toBe(width === '50%' ? 2160 : 4320);
  });
});

describe('a table in a header', () => {
  const header = async (doc: Document): Promise<{ xml: string; links: string }> => {
    const zip = new AdmZip(await doc.toBuffer());
    const name = zip.getEntries().map((e) => e.entryName).find((n) => /^word\/header\d*\.xml$/.test(n))!;
    return { xml: zip.readAsText(name), links: zip.readAsText(name.replace('word/', 'word/_rels/') + '.rels') };
  };

  it('keeps the links of its cells in the header, and takes a row', async () => {
    const doc = await Document.create();
    await doc.compose('Body.');
    await doc.batch([{ action: 'insert', type: 'table', target: 'header', headers: ['a', 'c'], rows: [['[x](https://example.com/in)', 'd']] } as never]);
    await doc.batch([{ action: 'table', operation: 'updateCell', target: 'header:table:1', rowIndex: 2, colIndex: 2, text: '[y](https://example.com/up)' } as never, style('header:table:1:r2', { italic: true })]);
    const { xml, links } = await header(doc);
    for (const url of ['https://example.com/in', 'https://example.com/up']) {
      const id = new RegExp(`Id="([^"]+)"[^>]*Target="${url}"`).exec(links)![1];
      expect(xml).toContain(`<w:hyperlink r:id="${id}"`);
    }
    expect(xml.match(/<w:i\/>/g)).toHaveLength(2);
  });
});

describe('cell operations with match', () => {
  const fills = async (operation: Record<string, unknown>): Promise<number> => {
    const doc = await table();
    await doc.batch([{ action: 'table', operation: 'setCellShading', fill: 'ABCDEF', ...operation } as never]);
    return new AdmZip(await doc.toBuffer()).readAsText('word/document.xml').split('w:fill="ABCDEF"').length - 1;
  };

  it('changes only the cells whose text holds it, in the table or in a range', async () => {
    expect(await fills({ target: 'table:1', match: '.0' })).toBe(4);
    expect(await fills({ target: 'table:1', rowIndex: 2, match: '.0' })).toBe(2);
    expect(await fills({ target: 'table:1:c1', match: '\\[\\d\\d\\]', regex: true })).toBe(1);
    await expect(fills({ target: 'table:1', match: 'absent' })).rejects.toThrow(/not found/);
  });
});

describe('style and formulas', () => {
  it('sizes and colours the formula with the text around it, and clearFormat takes that away again', async () => {
    const doc = await Document.create();
    await doc.compose('Size \\(d_k\\) here.');
    const id = (await doc.inspect()).split('\n').find((l) => l.includes('Size'))!.split('|')[0].trim().replaceAll('"', '');
    await doc.batch([style(id, { fontSize: 16, color: 'FF0000', bold: true })]);
    const xml = async (): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const sized = await xml();
    expect(sized).toMatch(/<m:r><w:rPr><w:color w:val="FF0000"\/><w:sz w:val="16"\/>(<w:szCs w:val="16"\/>)?<\/w:rPr><m:t>d<\/m:t><\/m:r>/);
    await doc.batch([{ action: 'clearFormat', target: id } as never]);
    expect(await xml()).not.toContain('<w:sz w:val="16"/>');
  });
});
