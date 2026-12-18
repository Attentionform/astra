import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const xmlOf = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
const cell = (extra: Record<string, unknown>) => ({ action: 'table', operation: 'updateCell', target: 'table:1', ...extra }) as never;

async function table(rows = '| \\(d_k\\) | **old** text |\n| a | b |'): Promise<Document> {
  const doc = await Document.create();
  await doc.compose(`| Name | Value |\n|---|---|\n${rows}\n`);
  return doc;
}

describe('updateCell and addRow read the marks that insert table reads', () => {
  it('writes bold, superscripts and a formula as formatting, not as characters', async () => {
    const doc = await table();
    await doc.batch([cell({ rowIndex: 3, colIndex: 2, text: '**90.1**<sup>†</sup> at \\(y^2\\)' })]);
    const xml = await xmlOf(doc);
    expect(xml).toMatch(/<w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>90\.1<\/w:t>/);
    expect(xml).toContain('<w:vertAlign w:val="superscript"/>');
    expect(xml).toMatch(/<m:sSup><m:e><m:r><m:t>y<\/m:t>/);
    expect(xml).not.toContain('**');
  });

  it('replaces a formula, and keeps the look of the cell', async () => {
    const doc = await table();
    await doc.batch([cell({ rowIndex: 2, colIndex: 1, text: '\\(d_v\\)' }), cell({ rowIndex: 1, colIndex: 1, text: '*Name*' })]);
    const xml = await xmlOf(doc);
    expect(xml).toContain('<m:t>v</m:t>');
    expect(xml).not.toContain('<m:t>k</m:t>');
    expect(xml).toMatch(/<w:b\/><w:i\/><w:color w:val="FFFFFF"\/><\/w:rPr><w:t[^>]*>Name/);
    await doc.batch([cell({ rowIndex: 2, colIndex: 1, text: 'plain' })]);
    expect(await xmlOf(doc)).not.toContain('<m:oMath');
  });

  it('records the old and the new content when the change is tracked', async () => {
    const doc = await table();
    await doc.batch([cell({ rowIndex: 2, colIndex: 1, text: '**x** \\(n\\)', trackChanges: true })]);
    const xml = await xmlOf(doc);
    expect(xml).toMatch(/<w:del [^>]*><m:oMath/);
    expect(xml).toMatch(/<w:ins [^>]*><w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>x<\/w:t><\/w:r>/);
  });

  it('keeps an escaped mark as the character, and compares text without marks piece by piece', async () => {
    const doc = await table();
    await doc.batch([cell({ rowIndex: 3, colIndex: 1, text: 'a \\* b snake_case' }), cell({ rowIndex: 2, colIndex: 2, text: 'old words' })]);
    const xml = await xmlOf(doc);
    expect(xml).toContain('>a * b snake_case<');
    expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t[^>]*>old<\/w:t>/);
  });

  it('writes the same in an added row', async () => {
    const doc = await table();
    await doc.batch([{ action: 'table', operation: 'addRow', target: 'table:1', cells: ['*it*', '\\(q\\) [site](https://example.com)'] } as never]);
    const xml = await xmlOf(doc);
    expect(xml).toMatch(/<w:i\/><\/w:rPr><w:t[^>]*>it<\/w:t>/);
    expect(xml).toContain('<m:t>q</m:t>');
    expect(xml).toContain('<w:hyperlink r:id=');
    expect(await doc.validate()).toBeTruthy();
  });
});

describe('mergeCells', () => {
  it('says which cells stacked their text, and updateCell then shows one', async () => {
    const doc = await table('| Classical | x |\n| Classical | y |');
    const merged = await doc.batch([{ action: 'table', operation: 'mergeCells', target: 'table:1', fromRow: 2, fromCol: 1, toRow: 3, toCol: 1 } as never]);
    expect(JSON.stringify(merged)).toContain('kept the text of 2 cells');
    expect(JSON.stringify(merged)).toContain('r2c1 \\"Classical\\", r3c1 \\"Classical\\"');
    await doc.batch([cell({ rowIndex: 2, colIndex: 1, text: 'Classical' })]);
    expect((await xmlOf(doc)).split('Classical').length - 1).toBe(1);
  });
});
