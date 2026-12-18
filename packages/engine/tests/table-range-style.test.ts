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
