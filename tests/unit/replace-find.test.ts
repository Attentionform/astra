import { describe, it, expect } from 'vitest';
import { XMLSerializer } from '@xmldom/xmldom';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const bold = '<w:rPr><w:b/></w:rPr>';
const body =
  '<w:p w14:paraId="00000011" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:t xml:space="preserve">The cat sat. The </w:t></w:r><w:r>' + bold + '<w:t>cat</w:t></w:r><w:r><w:t xml:space="preserve"> and the Cat ran.</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>Split wo</w:t></w:r><w:r>' + bold + '<w:t>rd here</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t xml:space="preserve">Keep </w:t></w:r><w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>cat</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> out</w:t></w:r></w:p>' +
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cat cell</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>dog</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
  '<w:p><w:r><w:t>end</w:t></w:r></w:p>';

async function open() {
  const parser = new DocxParser(makeDocx({ body }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const ids = ast.sections.flatMap((s) => s.nodes).filter((n) => n.type === 'paragraph').map((n) => n.id);
  return { parser, ast, engine, ids };
}
const run = (e: OperationEngine, op: Record<string, unknown>) => e.executeBatch({ operations: [op] } as never);
const xmlOf = (p: DocxParser) => new XMLSerializer().serializeToString(p.getDocumentDom());
const textOf = (ast: Awaited<ReturnType<typeof open>>['ast'], id: string) => ast.sections.flatMap((s) => s.nodes).find((n) => n.id === id)!.metadata.text;

describe('replace with find', () => {
  it('replaces one occurrence, across runs, and keeps the formatting around it', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[1], find: 'word', text: 'token' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(textOf(t.ast, t.ids[1])).toBe('Split token here');
    expect(xmlOf(t.parser)).toMatch(/<w:b\/><\/w:rPr><w:t[^>]*>[^<]*here/);
    expect(r.warnings.join(' ')).toMatch(/Replaced 1 occurrence/);
  });

  it('several matches without occurrence or all is refused and nothing changes', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'cat', text: 'dog' });
    expect(r.success).toBe(false);
    expect(r.errors[0].error).toMatch(/2 times/);
    expect(textOf(t.ast, t.ids[0])).toBe('The cat sat. The cat and the Cat ran.');
  });

  it('occurrence picks the nth match', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'cat', occurrence: 2, text: 'dog' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(textOf(t.ast, t.ids[0])).toBe('The cat sat. The dog and the Cat ran.');
    expect(xmlOf(t.parser)).toMatch(/<w:b\/><\/w:rPr><w:t[^>]*>dog<\/w:t>/);
  });

  it('all replaces every match, and matchCase:false includes other capitals', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'cat', all: true, matchCase: false, text: 'dog' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(textOf(t.ast, t.ids[0])).toBe('The dog sat. The dog and the dog ran.');
    expect(r.warnings.join(' ')).toMatch(/Replaced 3 occurrences/);
  });

  it('matchCase is on by default', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'cat', all: true, text: 'dog' });
    expect(textOf(t.ast, t.ids[0])).toBe('The dog sat. The dog and the Cat ran.');
    expect(r.warnings.join(' ')).toMatch(/Replaced 2 occurrences/);
  });

  it('zero matches is an error', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'zebra', text: 'x' });
    expect(r.success).toBe(false);
    expect(r.errors[0].error).toMatch(/not found|no match|zebra/i);
  });

  it('occurrence beyond the matches is an error', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[0], find: 'cat', occurrence: 9, text: 'x' });
    expect(r.success).toBe(false);
    expect(r.errors[0].error).toMatch(/Occurrence 9.*only 2/);
  });

  it('text that a tracked deletion removed is not matched', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[2], find: 'cat', text: 'x' });
    expect(r.success).toBe(false);
  });

  it('tracks only the changed characters', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[1], find: 'word', text: 'token', trackChanges: true, author: 'Rev' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const xml = xmlOf(t.parser);
    // The deletion spans two runs, so it is two w:del elements; together they hold exactly the matched text.
    const deleted = Array.from(xml.matchAll(/<w:delText[^>]*>([^<]*)<\/w:delText>/g), (m) => m[1]).filter((d) => d !== 'cat');
    expect(deleted.join('')).toBe('word');
    expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*token/);
  });

  it('works on a table cell', async () => {
    const t = await open();
    const table = t.ast.sections.flatMap((s) => s.nodes).find((n) => n.type === 'table')!;
    const r = await run(t.engine, { action: 'replace', target: `${table.id}:r1c1`, find: 'cat', text: 'bird' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(xmlOf(t.parser)).toContain('bird');
    expect(xmlOf(t.parser)).not.toContain('>cat cell<');
  });

  it("target 'document' replaces in every paragraph and cell and counts them", async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: 'document', find: 'cat', all: true, text: 'owl' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(textOf(t.ast, t.ids[0])).toBe('The owl sat. The owl and the Cat ran.');
    expect(xmlOf(t.parser)).toContain('owl cell');
    // 2 in paragraph 1 and 1 in the cell; the deleted "cat" does not count.
    expect(r.warnings.join(' ')).toMatch(/Replaced 3 occurrences of 'cat' in 2 paragraphs/);
  });

  it("target 'document' with no match anywhere is an error", async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: 'document', find: 'zebra', all: true, text: 'x' });
    expect(r.success).toBe(false);
  });

  it('without find, replace still sets the whole paragraph', async () => {
    const t = await open();
    const r = await run(t.engine, { action: 'replace', target: t.ids[3], text: 'finish' });
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    expect(textOf(t.ast, t.ids[3])).toBe('finish');
  });
});
