/**
 * A picture's `height` takes the same lengths as its `width`, on insert and on resize.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

/** A 2 by 1 pixel PNG. */
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAC0lEQVR4nGNgQAcAABIAAeRVjecAAAAASUVORK5CYII=';

async function batch(parser: DocxParser, operations: unknown[]) {
  return new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: operations as never });
}
const extent = (parser: DocxParser) => /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(new AdmZip(parser.rezip()).readAsText('word/document.xml'))!.slice(1).map(Number);
const image = (extra: Record<string, unknown>) => ({ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, id: 'pic', ...extra });

describe('image height as a length', () => {
  it.each(['image', 'insert'])('is read on %s, and the width follows the picture', async (action) => {
    const parser = DocxParser.createNewDocument('blank');
    const op = action === 'image' ? image({ height: '1in' }) : { action: 'insert', type: 'image', anchor: 'end', position: 'after', fileData: PNG, height: '1in' };
    const result = await batch(parser, [op]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(extent(parser)).toEqual([1828800, 914400]);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('is read on resize', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await batch(parser, [image({ width: '2in' })]);
    const ast = await parser.getAST();
    const target = ast.sections[0].nodes.find((n) => n.type === 'image')!.id;
    const result = await batch(parser, [{ action: 'image', operation: 'resize', target, height: '25.4mm' }]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(extent(parser)).toEqual([1828800, 914400]);
  });

  it.each([['50%', /only a width/], ['page', /only a width/], ['200', /has no unit/]])('refuses %s', async (height, message) => {
    const parser = DocxParser.createNewDocument('blank');
    const result = await batch(parser, [image({ height })]);
    expect(result.success).toBe(false);
    expect(String(result.errors[0].error)).toMatch(message);
  });
});
