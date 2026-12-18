/**
 * A template's Contents page lists its own headings and is built again from the headings when the body is composed, in the same transaction, with the page numbers the footers
 * print (the cover is not numbered, so Contents is page 1). A body with no heading gets the placeholder. insertTOC counts pages the same way.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, OperationEngine, composeDocument, validateDocxBuffer } from '../../packages/engine/src/internal';
import { CONTENTS_PLACEHOLDER } from '../../packages/engine/src/templates/lib';

const MD = '# Quarterly review\n\n## Results\n\nText of the results.\n\n## Outlook\n\nText of the outlook.\n\n### Risks\n\nText of the risks.\n';
const bodyText = (p: DocxParser): string => p.getDocumentDom().documentElement.textContent ?? '';
const tocEntries = (p: DocxParser): Array<{ text: string; page: string }> =>
  Array.from(p.getDocumentDom().getElementsByTagName('w:p'))
    .filter((e) => /TOC[123]/.test(e.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') ?? ''))
    .map((e) => {
      const t = Array.from(e.getElementsByTagName('w:t')).map((x) => x.textContent ?? '');
      return { text: t.slice(0, -1).join('').trim(), page: t[t.length - 1] ?? '' };
    });

describe('Contents page of a template', () => {
  it.each(['report', 'proposal'])('%s: composing builds the contents from the headings', async (template) => {
    const p = DocxParser.createNewDocument(template);
    expect(tocEntries(p).length).toBeGreaterThan(0);
    const done = await composeDocument(p, MD);
    expect(done.success).toBe(true);
    expect(bodyText(p)).not.toContain(CONTENTS_PLACEHOLDER);
    const entries = tocEntries(p);
    expect(entries.map((e) => e.text)).toEqual(expect.arrayContaining(['Results', 'Outlook', 'Risks']));
    // One Contents heading only: the template's own heading is replaced, not repeated.
    expect((bodyText(p).match(/Contents/g) ?? []).length).toBe(1);
    const valid = await validateDocxBuffer(p.rezip());
    expect(valid.ok, JSON.stringify(valid.errors)).toBe(true);
  });

  it('the stored page numbers are the printed ones: the cover is not numbered, so the first body page is 2', async () => {
    const p = DocxParser.createNewDocument('report');
    await composeDocument(p, MD);
    const pages = tocEntries(p).map((e) => Number(e.page));
    expect(pages.length).toBeGreaterThan(0);
    for (const n of pages) expect(Number.isInteger(n) && n >= 2).toBe(true);
    // Without the conversion the first heading would be on physical page 3.
    expect(Math.min(...pages)).toBe(2);
  });

  it('a compose with no heading puts the placeholder and still succeeds', async () => {
    const p = DocxParser.createNewDocument('report');
    const done = await composeDocument(p, 'Only a paragraph, no heading.\n');
    expect(done.success).toBe(true);
    expect(bodyText(p)).toContain(CONTENTS_PLACEHOLDER);
  });

  it('a second compose appends and leaves the contents it built', async () => {
    const p = DocxParser.createNewDocument('report');
    await composeDocument(p, MD);
    const before = tocEntries(p).map((e) => e.text);
    expect((await composeDocument(p, '## Appendix\n\nMore.\n')).success).toBe(true);
    expect(tocEntries(p).map((e) => e.text)).toEqual(before);
  });

  it('insertTOC on a document with an unnumbered cover counts pages the same way', async () => {
    const p = DocxParser.createNewDocument('report');
    await composeDocument(p, MD);
    const ast = await p.getAST();
    const engine = new OperationEngine(ast, p);
    const last = ast.sections[ast.sections.length - 1].nodes.slice(-1)[0].id;
    const res = await engine.executeBatch({ operations: [{ action: 'field', operation: 'insertTOC', anchor: last, position: 'after', title: 'Again' }] as never, sequential: true });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const all = tocEntries(p).map((e) => Number(e.page));
    // Both tables of contents list the same headings, so the same pages.
    expect(all.length % 2).toBe(0);
    expect(all.slice(0, all.length / 2)).toEqual(all.slice(all.length / 2));
    expect(Math.min(...all)).toBe(2);
  });
});
