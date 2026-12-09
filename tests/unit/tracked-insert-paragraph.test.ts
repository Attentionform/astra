/**
 * Row 74: a paragraph inserted with Track Changes marks its paragraph mark as well as its text, so Reject All gives back
 * the original paragraphs and Accept All keeps the new one (what Word writes when text is typed with Track Changes on).
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, createBlankDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';
import AdmZip from 'adm-zip';

function build(paragraphs: string[]): Buffer {
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  const body = paragraphs.map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('');
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`)));
  return zip.toBuffer();
}

async function open(paragraphs: string[]) {
  const parser = new DocxParser(build(paragraphs));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  return { parser, ast, engine };
}

const texts = (xml: string) => [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''));

const cases: [string, { position: 'before' | 'after'; anchorIndex: number; text: string }][] = [
  ['after the first paragraph', { position: 'after', anchorIndex: 0, text: 'NEW' }],
  ['before the first paragraph', { position: 'before', anchorIndex: 0, text: 'NEW' }],
  ['after the last paragraph', { position: 'after', anchorIndex: 2, text: 'NEW' }],
  ['before the last paragraph', { position: 'before', anchorIndex: 2, text: 'NEW' }],
  ['with empty text, after a paragraph', { position: 'after', anchorIndex: 1, text: '' }],
];

describe('insert type:paragraph with trackChanges', () => {
  for (const [name, c] of cases) {
    it(`${name}: reject all gives the original paragraphs, accept all keeps the new one`, async () => {
      const original = ['one', 'two', 'three'];
      const { parser, ast, engine } = await open(original);
      const anchor = (ast.sections[0].nodes as { id: string }[])[c.anchorIndex].id;
      const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor, position: c.position, text: c.text, trackChanges: true }] } as never);
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      const tracked = parser.readDocumentXml();
      expect(tracked).toMatch(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*<w:rPr><w:ins /);
      const expected = [...original];
      expected.splice(c.position === 'after' ? c.anchorIndex + 1 : c.anchorIndex, 0, c.text);

      const rejectP = new DocxParser(parser.rezip());
      const rejectAst = await rejectP.getAST();
      const rejected = await new OperationEngine(rejectAst, rejectP).executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] } as never);
      expect(rejected.success).toBe(true);
      expect(rejected.revisionResolution?.unresolved ?? []).toEqual([]);
      expect(texts(rejectP.readDocumentXml())).toEqual(original);

      const acceptP = new DocxParser(parser.rezip());
      const acceptAst = await acceptP.getAST();
      await new OperationEngine(acceptAst, acceptP).executeBatch({ operations: [{ action: 'trackedChange', operation: 'acceptAll' }] } as never);
      expect(texts(acceptP.readDocumentXml())).toEqual(expected);
      expect(acceptP.readDocumentXml()).not.toMatch(/<w:ins[ >]/);
      expect((await validateDocxBuffer(acceptP.rezip())).errors).toEqual([]);
    });
  }
});

describe('insert type:paragraph with a style (the CLI heading shorthand)', () => {
  it('writes the style into the paragraph and tracks it as one insertion; reject removes it whole', async () => {
    const { parser, ast, engine } = await open(['one', 'two']);
    const anchor = (ast.sections[0].nodes as { id: string }[])[0].id;
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor, position: 'after', text: 'Heading text', params: { style: 'Heading 1' }, trackChanges: true }] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const xml = parser.readDocumentXml();
    expect(xml).toMatch(/<w:pStyle w:val="Heading1"\/>/);
    expect(xml).not.toContain('pPrChange');
    const rejectP = new DocxParser(parser.rezip());
    const rejectAst = await rejectP.getAST();
    await new OperationEngine(rejectAst, rejectP).executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] } as never);
    expect(texts(rejectP.readDocumentXml())).toEqual(['one', 'two']);
  });

  it('refuses a style that is not a string', async () => {
    const { ast, engine } = await open(['one']);
    const anchor = (ast.sections[0].nodes as { id: string }[])[0].id;
    const result = await engine.executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor, position: 'after', text: 'x', params: { style: 3 } }] } as never);
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('params.style');
  });
});
