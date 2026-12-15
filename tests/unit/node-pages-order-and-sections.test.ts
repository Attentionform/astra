/**
 * The page estimate of a node counts the nodes in the order of the document (a node added after the file was read is not counted last)
 * and a section break that starts a new page ends the page.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';
import { buildEmbeddedNodePages, inDocumentOrder } from '../../packages/engine/src/parser/node-pages';

const para = (id: string, words = 5, raw = ''): { id: string; type: string; text: string; rawXml: string } => ({ id, type: 'paragraph', text: Array(words).fill('word').join(' '), rawXml: raw });
const SECT = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>';
const CONT = '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr></w:p>';

describe('page estimate', () => {
  it('a section break paragraph starts the next node on a new page', () => {
    const r = buildEmbeddedNodePages([para('a'), para('cut', 0, SECT), para('b')]);
    expect(r.nodePages).toEqual({ a: 1, cut: 1, b: 2 });
  });
  it('a continuous section break does not', () => {
    const r = buildEmbeddedNodePages([para('a'), para('cut', 0, CONT), para('b')]);
    expect(r.nodePages.b).toBe(1);
  });
  it('orders nodes by their place in the document, through content controls', async () => {
    const p = DocxParser.createNewDocument('report');
    await composeDocument(p, '# T\n\n## Results\n\nText.\n\n## Outlook\n\nText.\n');
    const summary = p.getStructuralSummary();
    const ordered = inDocumentOrder(p.getDocumentDom(), summary.nodes).map((n) => n.id);
    const texts = inDocumentOrder(p.getDocumentDom(), summary.nodes).map((n) => n.text.trim());
    // The contents (made after the file was created) come before the body that follows them.
    expect(texts.indexOf('Contents')).toBeGreaterThan(-1);
    expect(texts.indexOf('Contents')).toBeLessThan(texts.indexOf('Results'));
    expect(new Set(ordered).size).toBe(ordered.length);
  });
  it('a composed body is on a later page than the contents, and the cover is page 1', async () => {
    const p = DocxParser.createNewDocument('report');
    await composeDocument(p, '# T\n\n## Results\n\nText.\n');
    const s = p.getStructuralSummary();
    const pageOf = (text: string): number => {
      // The cover is tables: a node holds the text of its cells, so a table is found by a part of its text.
      const n = s.nodes.find((x) => x.text.trim() === text || (x.type === 'table' && x.text.includes(text)));
      return s.nodePages![n!.id];
    };
    expect(pageOf('Prepared for')).toBe(1);
    expect(pageOf('Contents')).toBe(2);
    expect(pageOf('Results')).toBe(3);
  });
});
