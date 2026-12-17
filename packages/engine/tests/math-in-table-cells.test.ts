/** Formulas in table cells and alerts: from Markdown and from an inserted table, as real Word equations that read back. */
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { composeDocument } from '../src/compose/markdown';
import { compileMarkdown } from '../src/compose/compile';
import { convertAstToMarkdown } from '../src/export/markdown';
import { ToonGenerator } from '../src/toon';

const count = (xml: string, tag: string): number => xml.match(new RegExp(`<${tag}[\\s>]`, 'g'))?.length ?? 0;

async function blank() {
  const parser = DocxParser.createNewDocument('blank');
  return { parser, engine: new OperationEngine(await parser.getAST(), parser) };
}
const markdownOf = async (parser: DocxParser): Promise<string> => convertAstToMarkdown(await parser.getAST());

describe('formulas in table cells', () => {
  it('an inserted table reads \\(...\\) as an equation and leaves dollars alone', async () => {
    const { parser, engine } = await blank();
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['Layer', 'Cost'], rows: [['Attention, \\(O(n^2 \\cdot d)\\)', '$5 to $10'], ['\\(d_{\\mathrm{model}}\\)', '**\\(k\\)** kernels']] }] as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(count(parser.readDocumentXml(), 'm:oMath')).toBe(3);
    const markdown = await markdownOf(parser);
    expect(markdown).toContain('\\(O(n^2\\cdot d)\\)');
    expect(markdown).toContain('\\(d_{\\mathrm{model}}\\)');
    expect(markdown).toContain('$5 to $10');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('a composed table and an alert read formulas, with dollars when asked', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const markdown = '| Model | \\(\\mathbb{R}^{d}\\) |\n|---|---|\n| $x_1$ | \\(\\Vert v \\Vert\\) |\n\n> [!NOTE]\n> solve \\(x+1\\) now\n';
    const composed = await composeDocument(parser, markdown, { dollarMath: true });
    expect(composed.success, JSON.stringify(composed.errors)).toBe(true);
    expect(count(parser.readDocumentXml(), 'm:oMath')).toBe(4);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('keeps a bar inside a formula in its cell, and a norm a norm', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const composed = await composeDocument(parser, '| a | b |\n|---|---|\n| \\(|x|\\) | \\(\\|v\\|\\) |\n\\(p(x|y)\\) | $|z|$\n\n`\\(|\\)` stays code\n', { dollarMath: true });
    expect(composed.success, JSON.stringify(composed.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(count(xml, 'm:oMath')).toBe(4);
    expect(xml).toContain('m:val="‖"');
    const markdown = await markdownOf(parser);
    expect(markdown).toContain('\\(\\left\\Vert v\\right\\Vert\\)');
    // Exported and read back, every formula is the same and the code is still code.
    const again = DocxParser.createNewDocument('blank');
    expect((await composeDocument(again, markdown)).success).toBe(true);
    expect(await markdownOf(again)).toBe(markdown);
  });

  it('names every formula of the cells that cannot be converted, and writes nothing', async () => {
    const { parser, engine } = await blank();
    const before = parser.readDocumentXml();
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['a'], rows: [['\\(\\oint x\\)'], ['\\(\\overrightarrow{y}\\)']] }] as never });
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('oint');
    expect(JSON.stringify(result.errors)).toContain('overrightarrow');
    expect(parser.readDocumentXml()).toBe(before);
  });

  it('does not read a formula out of a code span', async () => {
    const { parser, engine } = await blank();
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['a'], rows: [['`\\(\\oint\\) \\(\\bad\\)`']] }] as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(count(parser.readDocumentXml(), 'm:oMath')).toBe(0);
  });

  it('keeps refusing a formula inside a link', () => {
    expect(() => compileMarkdown('| a |\n|---|\n| [\\(x\\)](https://example.com) |\n')).toThrow(/inside a link/);
  });

  it('sizes a column by what the formula shows, not by its source', async () => {
    const { parser, engine } = await blank();
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['x', 'name'], rows: [['\\(\\mathrm{a}_{\\mathrm{b}}\\)', 'a longer plain name here']] }] as never });
    const widths = [...parser.readDocumentXml().matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    expect(widths[0]).toBeLessThanOrEqual(widths[1]);
  });
});

describe('what a reader sees of a cell', () => {
  it('shows its formulas, also in a cell that holds nothing else', async () => {
    const { parser, engine } = await blank();
    await engine.executeBatch({ operations: [{ action: 'insert', type: 'table', anchor: 'end', headers: ['\\(\\theta\\)', 'n'], rows: [['\\(\\frac{1}{2}\\)', 'all \\(x^2\\) here']] }] as never });
    const generator = new ToonGenerator();
    // The outline writes a backslash doubled.
    const toon = generator.renderToonText(generator.toon(await parser.getAST(), { fidelity: 'standard' })).replace(/\\\\/g, '\\');
    for (const formula of ['\\(\\theta\\)', '\\(\\frac{1}{2}\\)', 'all \\(x^2\\) here']) expect(toon).toContain(formula);
  });
});
