/**
 * An explicit `trackChanges: true` records an edit as a revision in a document where Track Changes is off, and
 * `author` and `date` attribute it, for every action that Word can record. Before, only insert, replace, delete,
 * table updateCell and style (inside `properties`) took these keys; the other trackable actions refused them, so a
 * tracked move, a tracked row or a tracked list could only be made by switching tracking on in the file.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';
import { operationExamples } from '../../packages/engine/src/operation-reference';
import { validateOperationStrict } from '../../packages/engine/src/operation-schema';
import { TRACKING_TABLE, trackingKeyOf } from '../../packages/engine/src/tracking-policy';

const AUTHOR = 'Reviewer';
const DATE = '2026-12-10T12:00:00Z';
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell('Task')}${cell('Owner')}</w:tr><w:tr>${cell('Design')}${cell('Ana')}</w:tr></w:tbl>`;

async function open() {
  // No <w:trackRevisions/>: tracking is off in the file.
  const parser = new DocxParser(makeDocx({ styles: '<w:docDefaults/>', body: p('First paragraph.') + p('Second paragraph.') + table + p('Last paragraph.') }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const ids = ast.sections.flatMap(s => s.nodes).map(n => ({ id: n.id, type: n.type, text: String((n as { metadata?: { text?: string } }).metadata?.text ?? '') }));
  const id = (text: string) => ids.find(n => n.text.startsWith(text))!.id;
  const tableId = ids.find(n => n.type === 'table')!.id;
  const xml = () => new AdmZip(parser.rezip(ast)).readAsText('word/document.xml');
  return { parser, ast, engine, id, tableId, xml };
}

const stamps = (xml: string) => [...xml.matchAll(/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|trPrChange|tblPrChange|tcPrChange) [^>]*w:author="([^"]*)"[^>]*w:date="([^"]*)"/g)]
  .map(m => [m[1], m[2], m[3]] as const);

describe('trackChanges, author and date on every action Word can record', () => {
  it('the schema takes them on every trackable operation, flat, and in params where the action has params', () => {
    const refused: string[] = [];
    for (const [name, example] of Object.entries(operationExamples())) {
      const cls = TRACKING_TABLE[trackingKeyOf(example)]?.cls;
      if (cls !== 'content' && cls !== 'property' && cls !== 'move') continue;
      const keys = example.action === 'coverPage' ? { trackChanges: true } : { trackChanges: true, author: AUTHOR, date: DATE };
      try { validateOperationStrict({ ...example, ...keys }); } catch (e) { refused.push(`${name}: ${String((e as Error).message).slice(0, 120)}`); }
    }
    expect(refused).toEqual([]);
  });

  it('a move is recorded as a tracked move by the given author, with tracking off in the file', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'move', target: s.id('First'), anchor: s.id('Last'), position: 'after', trackChanges: true, author: AUTHOR, date: DATE }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const kinds = stamps(s.xml());
    expect(kinds.map(k => k[0])).toEqual(expect.arrayContaining(['moveFrom', 'moveTo']));
    expect(kinds.every(([, author, date]) => author === AUTHOR && date === DATE)).toBe(true);
    expect(s.parser.listPackageRevisions().total).toBe(2);
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
  });

  it('a row added to a table is recorded by the given author', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'table', operation: 'addRow', target: s.tableId, afterIndex: 2, cells: ['Release', 'Mei'], trackChanges: true, author: AUTHOR, date: DATE }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const [row] = s.parser.listPackageRevisions().revisions;
    expect(row).toMatchObject({ kind: 'ins', scope: 'row', author: AUTHOR, text: 'Release | Mei' });
  });

  it('the same keys inside params work as well', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'table', operation: 'deleteRow', target: s.tableId, params: { index: 2, trackChanges: true, author: AUTHOR, date: DATE } }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.parser.listPackageRevisions().revisions.map(r => [r.kind, r.author])).toEqual([['del', AUTHOR]]);
  });

  it('a list, a page setup and a section split are recorded by the given author', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [
      { action: 'list', operation: 'create', target: s.id('Second'), listType: 'bullet', trackChanges: true, author: AUTHOR, date: DATE },
      { action: 'pageSetup', orientation: 'landscape', trackChanges: true, author: AUTHOR, date: DATE },
      { action: 'section', operation: 'split', target: s.id('Last'), trackChanges: true, author: AUTHOR, date: DATE },
    ] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const kinds = stamps(s.xml());
    expect(kinds.map(k => k[0])).toEqual(expect.arrayContaining(['pPrChange', 'sectPrChange']));
    expect(kinds.filter(([, author, date]) => author !== AUTHOR || date !== DATE)).toEqual([]);
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
  });

  it('a page number field in the footer is recorded by the given author', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'field', operation: 'insertPageNumber', target: 'footer', trackChanges: true, author: AUTHOR, date: DATE }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const footers = s.parser.listPackageRevisions().revisions;
    expect(footers.length).toBeGreaterThan(0);
    expect(footers.every(r => r.author === AUTHOR)).toBe(true);
  });

  it('trackChanges: false keeps an edit out of the revisions in a file where tracking is on', async () => {
    const parser = new DocxParser(makeDocx({ body: p('One.') + p('Two.'), settings: '<w:trackRevisions/>' }));
    const ast = await parser.getAST();
    const [first, second] = ast.sections.flatMap(sec => sec.nodes);
    const res = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'move', target: first.id, anchor: second.id, position: 'after', trackChanges: false }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(parser.listPackageRevisions().total).toBe(0);
  });

  it('a cover page takes trackChanges; its author and date stay the text of the cover', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'coverPage', title: 'Plan', author: 'A. Writer', date: '2026-11-02', trackChanges: true }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const revisions = s.parser.listPackageRevisions().revisions;
    expect(revisions.length).toBeGreaterThan(0);
    expect(revisions.some(r => r.author === 'A. Writer')).toBe(false);
    expect(s.xml()).toContain('A. Writer');
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
  });

  // A new section copies the section properties, and with them a pending change of those properties. The copy is a
  // revision of its own and needs its own id; a shared id made the saved file invalid.
  for (const [name, second] of [
    ['a tracked section split', (s: Awaited<ReturnType<typeof open>>) => ({ action: 'section', operation: 'split', target: s.id('Last'), trackChanges: true, author: AUTHOR, date: DATE })],
    ['a tracked section break', (s: Awaited<ReturnType<typeof open>>) => ({ action: 'insert', type: 'sectionBreak', anchor: s.id('Second'), position: 'after', trackChanges: true, author: AUTHOR, date: DATE })],
    ['an untracked section break', (s: Awaited<ReturnType<typeof open>>) => ({ action: 'insert', type: 'sectionBreak', anchor: s.id('Second'), position: 'after' })],
  ] as const) {
    it(`${name} after a tracked page setup gives each copied revision its own id`, async () => {
      const s = await open();
      const res = await s.engine.executeBatch({ operations: [{ action: 'pageSetup', orientation: 'landscape', trackChanges: true, author: AUTHOR, date: DATE }, second(s)] } as never);
      expect(res.success, JSON.stringify(res.errors)).toBe(true);
      const ids = [...s.xml().matchAll(/<w:sectPrChange [^>]*w:id="(\d+)"/g)].map(m => m[1]);
      expect(ids.length).toBe(2);
      expect(new Set(ids).size).toBe(2);
      expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
    });
  }

  // A tracked split puts the break in an inserted paragraph of its own, as Word does. That paragraph is one of the
  // document's blocks: without it the section checks after the batch could not find the break and warned.
  it('a tracked section split lists its break paragraph, so the sections stay checked', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [
      { action: 'section', operation: 'split', target: s.id('Last'), trackChanges: true, author: AUTHOR, date: DATE },
    ] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(res.warnings ?? []).toEqual([]);
    expect(s.ast.sections.length).toBe(2);
    const [first, second] = s.ast.sections;
    const breakBlock = first.nodes[first.nodes.length - 1];
    expect((breakBlock.xml as Element).getElementsByTagName('w:sectPr').length).toBe(1);
    expect((breakBlock.xml as Element).getAttribute('data-astra-id')).toBe(breakBlock.id);
    expect(String((second.nodes[0] as { metadata?: { text?: string } }).metadata?.text)).toMatch(/^Last/);
    // A later edit of the new section reaches it.
    const next = await s.engine.executeBatch({ operations: [{ action: 'pageSetup', sectionIndex: 1, orientation: 'landscape' }] } as never);
    expect(next.success, JSON.stringify(next.errors)).toBe(true);
    expect(next.warnings ?? []).toEqual([]);
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
  });

  // Word's Reject restores only the attributes the old properties write. Without w:orient the old page size left
  // the section marked landscape at portrait width in Word; the old page size now says portrait.
  it('a tracked change to landscape keeps the old orientation, so rejecting it gives portrait back', async () => {
    const s = await open();
    const res = await s.engine.executeBatch({ operations: [{ action: 'pageSetup', orientation: 'landscape', trackChanges: true, author: AUTHOR, date: DATE }] } as never);
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    const change = /<w:sectPrChange [^>]*>(.*?)<\/w:sectPrChange>/s.exec(s.xml())?.[1] ?? '';
    expect(change).toMatch(/<w:pgSz [^>]*w:orient="portrait"/);
    expect((await validateDocxBuffer(s.parser.rezip(s.ast))).ok).toBe(true);
    const back = await s.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] } as never);
    expect(back.success, JSON.stringify(back.errors)).toBe(true);
    const pgSz = /<w:pgSz [^>]*>/.exec(s.xml())?.[0] ?? '';
    expect(pgSz).not.toContain('landscape');
    expect(pgSz).toContain('w:w="12240"');
  });

  it('author and date inside params are checked as the top-level keys are', () => {
    for (const op of [
      { action: 'table', target: 't_001', op: 'setBorder', params: { date: 'yesterday' } },
      { action: 'table', target: 't_001', op: 'setBorder', params: { author: '' } },
      { action: 'move', target: 'a', anchor: 'b', position: 'after', params: { author: '' } },
      { action: 'style', target: 'a', bold: true, params: { author: ' ' } },
    ]) expect(() => validateOperationStrict(op as never), JSON.stringify(op)).toThrow(/params\.(author|date)/);
    expect(() => validateOperationStrict({ action: 'table', target: 't_001', op: 'setBorder', params: { author: 'R', date: DATE } } as never)).not.toThrow();
  });
});
