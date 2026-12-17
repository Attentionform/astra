/**
 * `replace` edits the words of a paragraph that holds equations or note marks, and leaves those where they are.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';
import { composeDocument } from '../src';

const SOURCE = 'For small \\(d_k\\) the two agree, and we scale by \\(\\frac{1}{\\sqrt{d_k}}\\).[[FN:4]]';

/** A saved and reopened document: one paragraph composed from Markdown, with a footnote at its end. */
async function open(markdown = SOURCE) {
  const first = DocxParser.createNewDocument('blank');
  const composed = await composeDocument(first, markdown);
  expect(composed.success, JSON.stringify(composed.errors)).toBe(true);
  const parser = new DocxParser(first.rezip());
  const ast = await parser.getAST();
  const node = ast.sections[0].nodes.find((n) => String(n.metadata.text).includes('small'))!;
  return { parser, ast, node };
}

async function apply(doc: Awaited<ReturnType<typeof open>>, operation: Record<string, unknown>) {
  return new OperationEngine(doc.ast, doc.parser).executeBatch({ operations: [{ action: 'replace', target: doc.node.id, ...operation }] as never });
}

const xml = (parser: DocxParser) => new AdmZip(parser.rezip()).readAsText('word/document.xml');
const equations = (parser: DocxParser) => xml(parser).match(/<m:oMath[ >][\s\S]*?<\/m:oMath>/g) ?? [];

describe('replace around inline math', () => {
  it('reads composed math as LaTeX after a reload', async () => {
    const { node } = await open();
    expect(node.metadata.text).toContain('\\(d_k\\)');
    expect(node.metadata.text).toContain('\\(\\frac{1}{\\sqrt{d_k}}\\)');
  });

  it.each([{}, { trackChanges: true }])('replaces a marker with find %j and keeps both equations', async (extra) => {
    const doc = await open();
    const before = equations(doc.parser);
    const result = await apply(doc, { find: '[[FN:4]]', text: '', ...extra });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(equations(doc.parser)).toEqual(before);
    expect(String(doc.node.metadata.text)).toContain('\\(d_k\\)');
    expect(String(doc.node.metadata.text)).not.toContain('FN:4');
    expect((await validateBuffer(doc.parser.rezip())).errors).toEqual([]);
  });

  it('replaces the whole text when the equations keep their text', async () => {
    const doc = await open();
    const before = equations(doc.parser);
    const result = await apply(doc, { text: String(doc.node.metadata.text).replace('[[FN:4]]', '').replace('two agree', 'two match') });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(equations(doc.parser)).toEqual(before);
    expect(xml(doc.parser)).toContain('match');
  });

  it('does not count a match inside an equation', async () => {
    const doc = await open();
    const before = equations(doc.parser);
    const result = await apply(doc, { find: 'k', text: 'K' });
    expect(result.success).toBe(false);
    expect(String(result.errors![0].error)).toContain('only inside an equation');
    expect(equations(doc.parser)).toEqual(before);
  });

  it('names the equation when new text would change it', async () => {
    const doc = await open();
    const result = await apply(doc, { text: 'For small values nothing changes.' });
    expect(result.success).toBe(false);
    expect(String(result.errors![0].error)).toContain('the equation \\(d_k\\)');
  });

  it('edits words beside a display equation', async () => {
    const doc = await open('A small lead-in.');
    const paragraph = doc.node.xml as Element;
    const make = (name: string) => paragraph.ownerDocument!.createElementNS('http://schemas.openxmlformats.org/officeDocument/2006/math', name);
    const [math, inner, run, text] = ['m:oMathPara', 'm:oMath', 'm:r', 'm:t'].map(make);
    text.appendChild(paragraph.ownerDocument!.createTextNode('x'));
    run.appendChild(text);
    inner.appendChild(run);
    math.appendChild(inner);
    paragraph.appendChild(math);
    const result = await apply(doc, { text: 'A short lead-in.' });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(xml(doc.parser)).toContain('<m:oMathPara');
    expect(xml(doc.parser)).toContain('short');
  });
});
