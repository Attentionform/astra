import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

// A failed batch puts the document back as it was before that batch. What earlier batches made and no save has written yet stays.

const markdown = 'First words here.\n\nPlain.\n\nOther.';
const idOf = async (doc: Document, pattern: RegExp): Promise<string> =>
  (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? '') && pattern.test(c.slice(4).join('|')))![0];
const parts = async (doc: Document) => {
  const zip = new AdmZip(await doc.toBuffer());
  return (name: string): string => (zip.getEntry(name) ? zip.readAsText(name) : '');
};

/** Fails in the engine, after the package was captured. */
const fail = async (doc: Document): Promise<void> => {
  await expect(doc.batch([{ action: 'replace', target: await idOf(doc, /First/), text: 'Changed.' }, { action: 'list', operation: 'remove', target: 'nope' }])).rejects.toThrow();
};

describe('a failed batch after successful ones', () => {
  it('keeps a list definition that an earlier batch made', async () => {
    const doc = await Document.create({ markdown });
    await doc.batch([{ action: 'list', operation: 'create', listType: 'numbered', start: 7, target: await idOf(doc, /Plain/) }]);
    await fail(doc);
    const read = await parts(doc);
    const used = /<w:numId w:val="(\d+)"/.exec(read('word/document.xml'))![1];
    expect(read('word/numbering.xml')).toMatch(new RegExp(`<w:num\\s[^>]*w:numId="${used}"`));
    expect(read('word/document.xml')).toContain('First words here.');
  });

  it('keeps a style that an earlier batch made', async () => {
    const doc = await Document.create({ markdown });
    await doc.batch([{ action: 'namedStyle', operation: 'create', styleName: 'Mine', properties: { bold: true } }]);
    await fail(doc);
    expect((await parts(doc))('word/styles.xml')).toContain('w:styleId="Mine"');
    await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'Mine', target: await idOf(doc, /Plain/) }]);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('keeps both inside a transaction that fails later', async () => {
    const doc = await Document.create({ markdown });
    await doc.batch([{ action: 'namedStyle', operation: 'create', styleName: 'Mine', properties: { bold: true } }]);
    const target = await idOf(doc, /Plain/);
    await doc.batch([{ action: 'list', operation: 'create', listType: 'numbered', start: 3, target }]);
    await expect(doc.transaction(async (t) => { await t.batch([{ action: 'list', operation: 'remove', target: 'nope' }]); })).rejects.toThrow();
    const read = await parts(doc);
    const used = /<w:numId w:val="(\d+)"/.exec(read('word/document.xml'))![1];
    expect(read('word/numbering.xml')).toMatch(new RegExp(`<w:num\\s[^>]*w:numId="${used}"`));
    expect(read('word/styles.xml')).toContain('w:styleId="Mine"');
  });
});
