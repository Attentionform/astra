/**
 * A batch or a Markdown input with several formulas that cannot be converted names all of them.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { composeDocument } from '../src/compose/markdown';

const equation = (latex: string, extra: Record<string, unknown> = {}) => ({ action: 'equation', operation: 'insert', anchor: 'end', latex, ...extra });
const text = (parser: DocxParser) => parser.getDocumentDom().getElementsByTagName('w:body')[0].textContent;

describe('equation errors of a batch', () => {
  it.each([{}, { sequential: false }])('are listed together with their operation numbers, and nothing is written (%j)', async (extra) => {
    const parser = DocxParser.createNewDocument('blank');
    const before = text(parser);
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({
      operations: [
        { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Kept out.' },
        equation('\\oint x'),
        equation('a+b'),
        equation('\\frac{a}{b', { mode: 'latex' }),
      ] as never,
      ...extra,
    });
    expect(result.success).toBe(false);
    const first = String(result.errors[0].error);
    expect(first).toContain('2 equations cannot be converted');
    expect(first).toMatch(/operation 1: .*\\oint/);
    expect(first).toMatch(/operation 3: .*brace/);
    expect(result.errors.map((e) => e.operationIndex)).toEqual([1, 3]);
    expect(text(parser)).toBe(before);
  });

  it('one failing equation is reported as before', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [equation('\\oint x')] as never });
    expect(result.success).toBe(false);
    expect(String(result.errors[0].error)).toContain('\\oint');
    expect(String(result.errors[0].error)).not.toContain('cannot be converted.');
  });
});

describe('formula errors of composed Markdown', () => {
  it('names every formula, block and inline, with the line of the inline ones', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const before = text(parser);
    await expect(composeDocument(parser, 'First \\(\\oint x\\) here.\n\n$$\n\\frac{a}{b\n$$\n\nLast \\(\\overrightarrow{v}\\).\n'))
      .rejects.toThrow(/3 formulas cannot be converted.*line 1: .*\\oint.*equation '\\frac\{a\}\{b'.*line 7: .*\\overrightarrow/s);
    expect(text(parser)).toBe(before);
  });
});
