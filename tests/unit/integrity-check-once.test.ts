import { describe, it, expect, vi } from 'vitest';
import { DocxParser } from '@attentionform/astra-engine';
import { DOMParser } from '../../packages/engine/src/ooxml/dom-parser';

/**
 * The integrity check of a save parses each XML part. The verdict depends on the bytes alone, so bytes that were
 * parsed once are not parsed again, while any other bytes are.
 */
function parsesOf(run: () => unknown): number {
  const spy = vi.spyOn(DOMParser.prototype, 'parseFromString');
  try {
    run();
    return spy.mock.calls.length;
  } finally {
    spy.mockRestore();
  }
}

const zipOf = (parser: DocxParser) => (parser as unknown as { zip: { updateFile(name: string, data: Buffer): void; readFile(name: string): Buffer } }).zip;

describe('the integrity check parses the same bytes once', () => {
  it('parses nothing the second time, and answers the same', () => {
    const parser = DocxParser.createNewDocument('report');
    let first: unknown;
    let second: unknown;
    expect(parsesOf(() => (first = parser.validateZipIntegrity()))).toBeGreaterThan(3);
    expect(parsesOf(() => (second = parser.validateZipIntegrity()))).toBe(0);
    expect(second).toEqual(first);
  });

  it('parses a part again once its bytes change, and keeps refusing a broken one', () => {
    const parser = DocxParser.createNewDocument('report');
    parser.validateZipIntegrity();
    const zip = zipOf(parser);
    const good = zip.readFile('word/styles.xml');
    zip.updateFile('word/styles.xml', good.subarray(0, good.length - 20));
    let first: ReturnType<DocxParser['validateZipIntegrity']> | undefined;
    expect(parsesOf(() => (first = parser.validateZipIntegrity()))).toBe(1);
    expect(first!.isValid).toBe(false);
    expect(parser.validateZipIntegrity()).toEqual(first);
    expect(() => parser.rezip()).toThrow(/Integrity Guard/);
    zip.updateFile('word/styles.xml', good);
    expect(parser.validateZipIntegrity().isValid).toBe(true);
  });
});
