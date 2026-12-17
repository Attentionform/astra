/** Numbered equations as Word fields, cited by label, renumbered when the document changes. */
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { fieldsIn } from '../src/operations/numbering';

async function blank() {
  const parser = DocxParser.createNewDocument('blank');
  const engine = new OperationEngine(await parser.getAST(), parser);
  const run = async (...operations: Record<string, unknown>[]) => {
    const result = await engine.executeBatch({ operations: operations as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    return result;
  };
  return { parser, engine, run };
}
const shown = (parser: DocxParser): string[] =>
  fieldsIn(parser.getDocumentDom().getElementsByTagName('w:body')[0]).map((f) => f.texts.map((t) => t.textContent).join(''));
const eq = (latex: string, more: Record<string, unknown> = {}) => ({ action: 'equation', operation: 'insert', anchor: 'end', latex, ...more });

describe('numbered equations', () => {
  it('writes a number field beside the formula, and none unless asked', async () => {
    const { parser, run } = await blank();
    await run(eq('a=b'), eq('c=d', { number: 'auto', label: 'softmax' }), eq('e=f', { number: 'auto' }), eq('g=h', { number: 'A.1', label: 'app' }));
    const xml = parser.readDocumentXml();
    expect(shown(parser)).toEqual(['1', '2']);
    expect(xml).toContain('SEQ Equation');
    expect(xml).toContain('w:name="_Ref_eq_softmax"');
    expect(xml).toContain('w:name="_Ref_eq_app"');
    expect(xml).toContain('A.1');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('renumbers when an equation is added before, moved or deleted', async () => {
    const { parser, run } = await blank();
    await run(eq('a=b', { number: 'auto', id: 'one' }), eq('c=d', { number: 'auto', id: 'two' }));
    await run(eq('z=0', { number: 'auto', anchor: 'one', position: 'before' }));
    expect(shown(parser)).toEqual(['1', '2', '3']);
    await run({ action: 'delete', target: 'one' });
    expect(shown(parser)).toEqual(['1', '2']);
  });

  it('refuses a label twice and a label that cannot be cited', async () => {
    const { engine, run } = await blank();
    await run(eq('a', { label: 'x' }));
    for (const label of ['X', 'has space', 'eq.' ]) {
      const result = await engine.executeBatch({ operations: [eq('b', { label })] as never });
      expect(result.success, label).toBe(false);
    }
  });

  it('a label alone numbers the equation, and left puts the number first', async () => {
    const { parser, run } = await blank();
    await run(eq('a', { label: 'l', numberSide: 'left' }));
    const cells = Array.from(parser.getDocumentDom().getElementsByTagName('w:tc'));
    expect(cells[0].textContent).toContain('SEQ Equation');
    expect(cells[1].getElementsByTagName('m:oMath').length).toBe(1);
  });

  it('replace keeps the number', async () => {
    const { parser, run } = await blank();
    await run(eq('a', { number: 'auto', id: 'n' }));
    await run({ action: 'equation', operation: 'replace', target: 'n', latex: 'b' });
    expect(shown(parser)).toEqual(['1']);
    expect(parser.getDocumentDom().getElementsByTagName('m:oMath')[0].textContent).toBe('b');
  });
});

describe('numbering settings and lettered lines', () => {
  const head = (id: string, text: string) => ({ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', id, text, style: 'Heading1' });

  it('writes numbers with the heading number, starting again in each, and rewrites the ones that are there', async () => {
    const { parser, run, engine } = await blank();
    const early = await engine.executeBatch({ operations: [{ action: 'field', operation: 'setNumbering', equationFormat: '({chapter}.{n})' }] as never });
    expect(early.success).toBe(false);
    await run(head('h1', 'One'), eq('a', { label: 'x' }), head('h2', 'Two'), eq('b', { number: 'auto' }),
      { action: 'list', operation: 'create', target: ['h1', 'h2'], listType: 'outline' });
    await run({ action: 'field', operation: 'setNumbering', equationFormat: '({chapter}.{n})', restart: 'heading1' });
    expect(shown(parser)).toEqual(['1', '1', '2', '1']);
    await run(eq('c', { number: 'auto' }));
    expect(shown(parser)).toEqual(['1', '1', '2', '1', '2', '2']);
    await run({ action: 'field', operation: 'setNumbering', equationFormat: '[{n}]', restart: 'none' });
    expect(shown(parser)).toEqual(['1', '2', '3']);
    expect(parser.readDocumentXml()).toContain('_Ref_eq_x');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('letters the lines of an aligned block under one number', async () => {
    const { parser, run } = await blank();
    await run(eq('\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}', { number: 'auto-sub', label: 'pair' }), eq('e', { number: 'auto' }));
    expect(shown(parser)).toEqual(['1', 'a', '1', 'b', '2']);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });
});
