/**
 * A font an operation starts to use is listed in the font table, so the export check has nothing to report.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { runPreflightChecks } from '../src/export/preflight';

const paragraph = { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Body.', id: 'a' };

async function run(parser: DocxParser, operations: unknown[]) {
  const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: operations as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
}

const listed = (bytes: Buffer) => [...new AdmZip(bytes).readAsText('word/fontTable.xml').matchAll(/<w:font w:name="([^"]+)"/g)].map((m) => m[1]);

describe('the font table follows the fonts in use', () => {
  it.each([
    ['style', [paragraph, { action: 'style', target: 'a', fontFamily: 'Times New Roman' }]],
    ['namedStyle', [{ action: 'namedStyle', operation: 'modify', styleName: 'Normal', properties: { fontFamily: 'Times New Roman' } }, paragraph]],
    ['style on part of the text', [paragraph, { action: 'style', target: 'a', match: 'Body', fontFamily: 'Times New Roman' }]],
  ])('lists a font that %s names, once', async (_label, operations) => {
    const parser = DocxParser.createNewDocument('blank');
    await run(parser, operations);
    await run(parser, [{ ...paragraph, id: 'b' }]);
    const bytes = parser.rezip();
    expect(listed(bytes).filter((name) => name === 'Times New Roman')).toHaveLength(1);
    expect((await validateBuffer(bytes)).errors).toEqual([]);
    expect(JSON.stringify(runPreflightChecks(bytes))).not.toContain('E_FONT_REF');
  });

  it('lists the symbol font of a checkbox', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await run(parser, [{ ...paragraph, params: { checkbox: true } }]);
    expect(listed(parser.rezip())).toContain('MS Gothic');
  });

  it('leaves a name the file already lacked as it was', async () => {
    const seed = DocxParser.createNewDocument('blank');
    await run(seed, [paragraph]);
    const zip = new AdmZip(seed.rezip());
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:r>', '<w:r><w:rPr><w:rFonts w:ascii="Old Missing Face"/></w:rPr>')));
    const parser = new DocxParser(zip.toBuffer());
    const before = listed(parser.rezip());
    await run(parser, [{ ...paragraph, id: 'b', text: 'More.' }]);
    expect(listed(parser.rezip())).toEqual(before);
  });
});
