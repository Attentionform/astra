/** A contents field that shows its own waiting text until Word builds it (C16). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { withAdvice } from '../helpers/advice';

const waiting = { action: 'field', operation: 'insertTOC', anchor: 'end', title: 'Contents', placeholderText: 'Right-click and choose Update Field.' };
const xmlOf = async (operations: unknown[]): Promise<string> => {
  const doc = await Document.create();
  await doc.batch(operations as never);
  return new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
};

describe('insertTOC with placeholderText', () => {
  it('needs no heading, and writes one field whose result is the text', async () => {
    const xml = await xmlOf([waiting]);
    expect(xml).toContain('TOC \\o "1-3" \\h \\z \\u');
    expect(xml).toContain('Right-click and choose Update Field.');
    expect([...xml.matchAll(/w:fldCharType="(\w+)"/g)].map((m) => m[1])).toEqual(['begin', 'separate', 'end']);
    expect(xml).toContain('w:dirty="true"');
    expect(xml).not.toContain('<w:hyperlink');
  });

  it('writes the text also when there are headings: Word builds the entries', async () => {
    const xml = await xmlOf([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Summary', id: 'h' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Heading 1', target: 'h' },
      waiting,
    ]);
    expect(xml).toContain('Right-click and choose Update Field.');
    expect(xml).not.toContain('<w:hyperlink');
  });

  it('leaves the look of the title to its style', async () => {
    const xml = await xmlOf([waiting]);
    expect(xml).toMatch(/<w:pStyle w:val="TOCHeading"\/><\/w:pPr><w:r><w:t>Contents<\/w:t><\/w:r>/);
  });

  it('without it, a document with no heading is still refused, and the remedy names it', async () => {
    await expect(withAdvice(xmlOf([{ ...waiting, placeholderText: undefined }]))).rejects.toThrow(/heading.*placeholderText/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([waiting]);
    expect(out.cli).toContain('Right-click and choose Update Field.');
    // The id of a contents field comes from the clock of the save and is not part of the body.
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
