/** Labels and cross-references: what a reference shows, and that it follows the document. */
import { describe, it, expect } from 'vitest';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { fieldsIn } from '../src/operations/numbering';

async function blank() {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const run = async (...operations: Record<string, unknown>[]) => {
    const result = await engine.executeBatch({ operations: operations as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    return result;
  };
  const body = () => parser.getDocumentDom().getElementsByTagName('w:body')[0];
  const fields = () => fieldsIn(body()).map((f) => `${f.instruction.trim().split(/\s+/)[0]}=${f.texts.map((t) => t.textContent).join('')}`);
  const ids = () => ast.sections.flatMap((s) => s.nodes).map((n) => n.id);
  return { parser, engine, run, fields, body, ids };
}
const eq = (label: string, more: Record<string, unknown> = {}) => ({ action: 'equation', operation: 'insert', anchor: 'end', latex: label, label, ...more });
const para = (id: string, text: string, more: Record<string, unknown> = {}) => ({ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', id, text, ...more });
const cite = (anchor: string, kind: string, label: string, more: Record<string, unknown> = {}) => ({ action: 'field', operation: 'insertRef', anchor, kind, label, ...more });

describe('cross-references', () => {
  it('cites an equation, and follows it when one is added before', async () => {
    const { parser, run, fields, ids } = await blank();
    await run(eq('a', { id: 'first' }), para('p1', 'See  here.'), cite('p1', 'eq', 'a', { offset: 4, format: 'bracketed' }));
    expect(fields()).toEqual(['SEQ=1', 'REF=1']);
    expect(parser.getDocumentDom().documentElement.textContent).toContain('See (');
    await run(eq('z', { anchor: ids()[0], position: 'before' }));
    expect(fields()).toEqual(['SEQ=1', 'SEQ=2', 'REF=2']);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('writes ?? for an unknown label, and refuses it when strict', async () => {
    const { engine, run } = await blank();
    const soft = await run(para('p1', 'See '), cite('p1', 'eq', 'missing'));
    expect(soft.warnings.join(' ')).toContain("no eq label 'missing'");
    const hard = await engine.executeBatch({ operations: [cite('p1', 'eq', 'missing', { strict: true })] as never });
    expect(hard.success).toBe(false);
  });

  it('cites a numbered heading by its number, and an unnumbered one by its text', async () => {
    const { run, fields } = await blank();
    await run(
      para('h1', 'Model', { style: 'Heading1' }),
      para('h2', 'Attention', { style: 'Heading1' }),
      { action: 'field', operation: 'setLabel', anchor: 'h2', kind: 'sec', label: 'att' },
      para('p', 'In '),
      cite('p', 'sec', 'att', { format: 'full' }),
    );
    expect(fields()).toEqual(['REF=Attention']);
    await run({ action: 'list', operation: 'create', target: ['h1', 'h2'], listType: 'outline' });
    await run(cite('p', 'sec', 'att'));
    expect(fields()[1]).toBe('REF=2');
  });

  it('cites a footnote by its mark, and follows an earlier footnote', async () => {
    const { run, fields } = await blank();
    await run(
      para('a', 'First.'), para('b', 'Second.'),
      { action: 'footnote', operation: 'insert', anchor: 'b', text: 'note' },
      { action: 'field', operation: 'setLabel', anchor: 'b', kind: 'fn', label: 'n' },
      para('c', 'See '), cite('c', 'fn', 'n'),
    );
    expect(fields()).toEqual(['NOTEREF=1']);
    await run({ action: 'footnote', operation: 'insert', anchor: 'a', text: 'earlier' });
    expect(fields()).toEqual(['NOTEREF=2']);
  });

  it('cites a page by its estimate, without asking Word to update on open', async () => {
    const { parser, run, fields } = await blank();
    await run(para('a', 'Target'), { action: 'field', operation: 'setLabel', anchor: 'a', kind: 'page', label: 't' }, para('c', 'On page '), cite('c', 'page', 't'));
    expect(fields()).toEqual(['PAGEREF=1']);
    expect(parser.getZipAdapter().readText('word/settings.xml')).not.toContain('updateFields');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });
});

describe('numbered captions', () => {
  const table = (id: string) => ({ action: 'insert', type: 'table', anchor: 'end', position: 'after', id, headers: ['A'], rows: [['1']] });
  const caption = (target: string, captionText: string, label: string) => ({ action: 'table', operation: 'setCaption', target, captionText, label });

  it('numbers labelled captions, replaces a typed number, and follows a new caption before them', async () => {
    const { parser, run, fields, body, ids } = await blank();
    await run(table('t1'), para('gap', ''), table('t2'), caption('t2', 'Table 7: Second', 'two'), para('p', 'See '), cite('p', 'tab', 'two', { format: 'full' }));
    expect(fields()).toEqual(['SEQ=1', 'REF=1']);
    await run(caption('t1', 'First', 'one'));
    expect(fields()).toEqual(['SEQ=1', 'SEQ=2', 'REF=2']);
    const text = body().textContent ?? '';
    expect(text).not.toContain('7');
    expect(ids().length).toBeGreaterThan(4);
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('sets the same caption again without a second field', async () => {
    const { run, fields } = await blank();
    await run(table('t1'), caption('t1', 'Table 1: Results', 'r'));
    await run(caption('t1', 'Table 1: Final results', 'r'));
    expect(fields()).toEqual(['SEQ=1']);
  });

  it('labels a caption that is already there', async () => {
    const { run, fields } = await blank();
    await run(table('t1'), { action: 'table', operation: 'setCaption', target: 't1', captionText: 'Table 1: Results' });
    expect(fields()).toEqual([]);
    await run(caption('t1', 'Table 1: Results', 'r'), para('p', 'In table '), cite('p', 'tab', 'r'));
    expect(fields()).toEqual(['SEQ=1', 'REF=1']);
  });
});

describe('deleting something cited', () => {
  const setUp = async () => {
    const doc = await blank();
    await doc.run(eq('a', { id: 'q' }), para('p', 'By '), cite('p', 'eq', 'a', { format: 'bracketed' }), para('other', 'Other'));
    return doc;
  };

  it('is refused and says where the references are', async () => {
    const { engine, fields } = await setUp();
    const result = await engine.executeBatch({ operations: [{ action: 'delete', target: 'q' }] as never });
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('eq:a is still cited');
    expect(fields()).toEqual(['SEQ=1', 'REF=1']);
  });

  it('keeps the text or removes the reference when asked', async () => {
    for (const [references, text] of [['convert-to-text', 'By (1)'], ['remove', 'By ()']] as const) {
      const { run, fields, body, parser } = await setUp();
      await run({ action: 'delete', target: 'q', references });
      expect(fields(), references).toEqual([]);
      expect(body().textContent, references).toContain(text);
      expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
    }
  });

  it('is refused when tracked too, and unlinks as a tracked change', async () => {
    const { engine, run, parser } = await setUp();
    const refused = await engine.executeBatch({ operations: [{ action: 'delete', target: 'q', trackChanges: true }] as never });
    expect(refused.success).toBe(false);
    await run({ action: 'delete', target: 'q', trackChanges: true, references: 'remove' });
    expect(parser.readDocumentXml()).toContain('w:delInstrText');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
  });

  it('labels a footnote as it is inserted', async () => {
    const { run, fields } = await blank();
    await run(para('a', 'Text'), { action: 'footnote', anchor: 'a', text: 'n', label: 'src' }, para('c', 'See '), cite('c', 'fn', 'src'));
    expect(fields()).toEqual(['NOTEREF=1']);
  });
});

describe('tracked', () => {
  it('records a numbered equation and a reference as insertions that reject cleanly', async () => {
    const { parser, engine, run, body, fields } = await blank();
    await run(para('p', 'By '));
    await run(eq('a', { trackChanges: true }), cite('p', 'eq', 'a', { trackChanges: true }));
    expect(parser.readDocumentXml()).toContain('<w:ins ');
    expect((await validateBuffer(parser.rezip())).errors).toEqual([]);
    const rejected = await engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] as never });
    expect(rejected.success, JSON.stringify(rejected.errors)).toBe(true);
    expect(fields()).toEqual([]);
    expect(body().textContent).toBe('By ');
  });
});
