/**
 * ASTra lists and resolves tracked changes as Word does. Word's rule, measured through COM on 33 small documents
 * (scratch/owner-gates/grouping, 2026-12-10): one change is a stretch of revisions of one kind by one author with
 * nothing unchanged between them, whatever their dates. A run of text, a paragraph mark, the next paragraph and the
 * rows of a table join; unchanged text, an unchanged paragraph mark, a cell boundary and the edge of a table break.
 * A row marked inserted or deleted is one change with everything of its kind by its author inside it, and rows that
 * follow each other join. Another author's edit inside such a row stays a change of its own.
 *
 * Choosing any id of a change resolves the whole change, as clicking in it and pressing Accept does in Word.
 * Choosing a paragraph with `target` resolves only the revisions inside it, as selecting its text first does; the
 * mark that ends a cell of an inserted or deleted row stays with the row, as in Word.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const A = 'Reviewer';
const B = 'Editor';
const D1 = '2026-12-10T10:00:00Z';
const D2 = '2026-12-10T11:00:00Z';
let nid = 100;
const stamp = (a = A, d = D1) => `w:author="${a}" w:date="${d}" w:id="${++nid}"`;
const r = (t: string, rpr = '') => `<w:r>${rpr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const dr = (t: string) => `<w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>`;
const ins = (t: string, a = A, d = D1, rpr = '') => `<w:ins ${stamp(a, d)}>${r(t, rpr)}</w:ins>`;
const del = (t: string, a = A, d = D1) => `<w:del ${stamp(a, d)}>${dr(t)}</w:del>`;
const mark = (kind: 'ins' | 'del', a = A, d = D1) => `<w:pPr><w:rPr><w:${kind} ${stamp(a, d)}/></w:rPr></w:pPr>`;
const p = (body: string, pmark = '') => `<w:p>${pmark}${body}</w:p>`;
const tc = (body: string, tcpr = '') => `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/>${tcpr}</w:tcPr>${body}</w:tc>`;
const tr = (cells: string, trpr = '') => `<w:tr><w:trPr><w:cantSplit/>${trpr}</w:trPr>${cells}</w:tr>`;
const tbl = (rows: string, cols = 3) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${3120 * cols}" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3120"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`;
const plainRow = (...texts: string[]) => tr(texts.map((t) => tc(p(r(t)))).join(''));
const insRow = (texts: string[], a = A, d = D1, extra: Record<number, string> = {}) =>
  tr(texts.map((t, k) => tc(p((t ? ins(t, a, d) : '') + (extra[k] ?? ''), mark('ins', a, d)))).join(''), `<w:ins ${stamp(a, d)}/>`);
const delRow = (texts: string[], a = A, d = D1, extra: Record<number, string> = {}) =>
  tr(texts.map((t, k) => tc(p((extra[k] ?? '') + (t ? del(t, a, d) : ''), mark('del', a, d)))).join(''), `<w:del ${stamp(a, d)}/>`);
const head = () => plainRow('Task', 'Owner', 'Due');
const row1 = () => plainRow('Design', 'Ana', 'Mon');
const rpc = (t: string, a = A) => `<w:r><w:rPr><w:b/><w:rPrChange ${stamp(a)}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
const ppc = (t: string, a = A) => `<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange ${stamp(a)}><w:pPr/></w:pPrChange></w:pPr>${r(t)}</w:p>`;
const tail = p(r('End.'));
/** A row of a two-column table whose second cell was inserted, with its text. */
const colRow = (left: string, right: string) => tr(tc(p(r(left))) + tc(p(right ? ins(right) : '', mark('ins')), `<w:cellIns ${stamp()}/>`));
/** A moved paragraph. Word ends the range after the paragraph; a range that ends inside it leaves the mark out. */
const moved = (side: 'moveFrom' | 'moveTo', text: string, endInside: boolean) => {
  const range = ++nid;
  const end = `<w:${side}RangeEnd w:id="${range}"/>`;
  return `<w:p><w:pPr><w:rPr><w:${side} ${stamp()}/></w:rPr></w:pPr><w:${side}RangeStart w:id="${range}" w:name="move1" w:author="${A}" w:date="${D1}"/>`
    + `<w:${side} ${stamp()}>${r(text)}</w:${side}>${endInside ? end : ''}</w:p>${endInside ? '' : end}`;
};

/** Each case with the number of changes Word lists for it (COM `Document.Revisions.Count`). */
const CASES: Record<string, { body: () => string; word: number; astra?: number }> = {
  'c01 inserted row': { body: () => tbl(head() + row1() + insRow(['Release', 'Ana', 'Sun'])) + tail, word: 1 },
  'c02 deleted row': { body: () => tbl(head() + row1() + delRow(['Build', 'Raj', 'Wed'])) + tail, word: 1 },
  // Word counts 1 here and lists the other author's edit only once the row is accepted; ASTra lists it from the start.
  'c03 inserted row with another author\'s edit inside': { body: () => tbl(head() + row1() + insRow(['Release', 'Ana', 'Sun'], A, D1, { 1: ins(' and Raj', B, D2) })) + tail, word: 1, astra: 2 },
  'c04 inserted row with a later edit by the same author': { body: () => tbl(head() + row1() + insRow(['Release', 'Ana', 'Sun'], A, D1, { 1: ins(' and Raj', A, D2) })) + tail, word: 1 },
  'c05 inserted row with a two-paragraph cell': {
    body: () => tbl(head() + row1() + tr(tc(p(ins('Release'), mark('ins')) + p(ins('notes'), mark('ins'))) + tc(p(ins('Ana'), mark('ins'))) + tc(p(ins('Sun'), mark('ins'))), `<w:ins ${stamp()}/>`)) + tail,
    word: 1,
  },
  'c06 two inserted rows': { body: () => tbl(head() + row1() + insRow(['Release', 'Ana', 'Sun']) + insRow(['Launch', 'Mei', 'Mon'])) + tail, word: 1 },
  'c07 inserted paragraph': { body: () => p(r('First paragraph.')) + p(ins('A new paragraph.'), mark('ins')) + p(r('Last paragraph.')), word: 1 },
  'c08 two inserted paragraphs': { body: () => p(r('First.')) + p(ins('New one.'), mark('ins')) + p(ins('New two.'), mark('ins')) + p(r('Last.')), word: 1 },
  'c09 insertion in two runs': { body: () => p(r('Start ') + ins('bold', A, D1, '<w:rPr><w:b/></w:rPr>') + ins(' plain') + r(' end.')), word: 1 },
  'c10 insertion by one author at two times': { body: () => p(r('Start ') + ins('one', A, D1) + ins(' two', A, D2) + r(' end.')), word: 1 },
  'c11 replacement': { body: () => p(r('Pay ') + del('100') + ins('120') + r(' dollars.')), word: 2 },
  'c12 inserted table': { body: () => p(r('Before.')) + tbl(insRow(['a', 'b', 'c']) + insRow(['d', 'e', 'f'])) + p(r('After.')), word: 1 },
  // The cell marks are one change; the text inserted in the cells is listed apart, and resolved with the column.
  'c13 inserted column': { body: () => tbl(colRow('Task', 'Note') + colRow('Design', 'x') + colRow('Build', ''), 2) + tail, word: 3 },
  'c14 formatting next to an insertion': { body: () => p(r('Plain ') + rpc('now bold') + ins(' added') + r(' end.')), word: 2 },
  'c15 deleted row holding another author\'s insertion': { body: () => tbl(head() + row1() + delRow(['Build', 'Raj', 'Wed'], A, D1, { 2: ins('Thu ', B, D2) })) + tail, word: 2 },
  'c16 inserted row with empty cells': { body: () => tbl(head() + row1() + insRow(['Release', '', ''])) + tail, word: 1 },
  'c17 inserted paragraph, then an inserted row': { body: () => p(r('Before.')) + p(ins('Added text.'), mark('ins')) + tbl(head() + row1() + insRow(['Release', 'Ana', 'Sun'])) + tail, word: 2 },
  'c18 formatting of two runs': { body: () => p(r('Plain ') + rpc('one') + rpc(' two') + r(' end.')), word: 1 },
  'c19 paragraph formatting of two paragraphs': { body: () => ppc('First centred.') + ppc('Second centred.') + p(r('Last.')), word: 1 },
  'c20 two deleted paragraphs': { body: () => p(r('Keep.')) + p(del('Gone one.'), mark('del')) + p(del('Gone two.'), mark('del')) + p(r('Keep too.')), word: 1 },
  'c22 two authors side by side': { body: () => p(r('Start ') + ins('one', A) + ins(' two', B) + r(' end.')), word: 2 },
  'c23 insertions across an unchanged paragraph mark': { body: () => p(r('First ') + ins('added')) + p(ins('more ') + r('second.')), word: 2 },
  'c24 insertions across an inserted paragraph mark': { body: () => p(r('First ') + ins('added'), mark('ins')) + p(ins('more ') + r('second.')), word: 1 },
  'c25 inserted row, then a deleted row': { body: () => tbl(head() + insRow(['Release', 'Ana', 'Sun']) + delRow(['Build', 'Raj', 'Wed'])) + tail, word: 2 },
  'c26 inserted rows apart': { body: () => tbl(head() + insRow(['Release', 'Ana', 'Sun']) + row1() + insRow(['Launch', 'Mei', 'Mon'])) + tail, word: 2 },
  'c27 insertions in cells side by side': { body: () => tbl(head() + tr(tc(p(r('Design ') + ins('x'))) + tc(p(ins('y') + r(' Ana'))) + tc(p(r('Mon'))))) + tail, word: 2 },
  'c28 deleted table': { body: () => p(r('Before.')) + tbl(delRow(['a', 'b', 'c']) + delRow(['d', 'e', 'f'])) + p(r('After.')), word: 1 },
  'c29 insertions around a bookmark': { body: () => p(r('Start ') + ins('one') + '<w:bookmarkStart w:id="0" w:name="bm"/><w:bookmarkEnd w:id="0"/>' + ins(' two') + r(' end.')), word: 1 },
  // Word lists the moved text and, apart, the paragraph mark as a deletion and an insertion.
  'c36 move whose ranges end before the paragraph marks': { body: () => p(r('Intro.')) + moved('moveFrom', 'Move me.', true) + p(r('Middle.')) + moved('moveTo', 'Move me.', true) + tail, word: 4 },
  'c37 move whose ranges end after the paragraph marks': { body: () => p(r('Intro.')) + moved('moveFrom', 'Move me.', false) + p(r('Middle.')) + moved('moveTo', 'Move me.', false) + tail, word: 2 },
  'c30 replacement in a cell, then an inserted row': { body: () => tbl(head() + tr(tc(p(r('Build'))) + tc(p(del('Raj') + ins('Ana'))) + tc(p(r('Wed')))) + insRow(['Release', 'Ana', 'Sun'])) + tail, word: 3 },
};

async function open(body: string) {
  const parser = new DocxParser(makeDocx({ body, settings: '<w:trackRevisions/>' }));
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const list = () => parser.listPackageRevisions();
  const xml = () => new AdmZip(parser.rezip(ast)).readAsText('word/document.xml');
  const run = (op: Record<string, unknown>) => engine.executeBatch({ operations: [{ action: 'trackedChange', ...op }] } as never);
  const rows = () => (xml().match(/<w:tr[ >]/g) ?? []).length;
  const paragraphs = () => (xml().match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map(par => (par.match(/<w:t[ >][^<]*/g) ?? []).map(t => t.replace(/^<[^>]*>/, '')).join(''));
  return { parser, ast, list, xml, run, rows, paragraphs, save: () => parser.rezip(ast) };
}
const idOf = (xml: string, text: string) => Number(xml.match(new RegExp(`<w:(?:ins|del) [^>]*w:id="(\\d+)"[^>]*><w:r><w:(?:t|delText) xml:space="preserve">${text}<`))![1]);
const cellParagraphId = (s: Awaited<ReturnType<typeof open>>, text: string) =>
  s.list().revisions.flatMap(e => e.pieces ?? []).find(piece => piece.text === text)!.nodeId as string;

describe('tracked changes are listed as Word lists them', () => {
  for (const [name, c] of Object.entries(CASES)) {
    it(`${name}: ${c.astra ?? c.word}`, async () => {
      const s = await open(c.body());
      expect(s.list().total).toBe(c.astra ?? c.word);
      expect(s.parser.countPackageRevisions()).toBe(c.astra ?? c.word);
    });
  }

  it('an inserted row is one entry with every id, the text of its cells and one piece per cell', async () => {
    const s = await open(CASES['c01 inserted row'].body());
    const [entry] = s.list().revisions;
    expect(entry).toMatchObject({ kind: 'ins', scope: 'row', author: A, text: 'Release | Ana | Sun' });
    expect(entry.ids).toHaveLength(7);
    expect(entry.id).toBe(entry.ids[0]);
    expect(entry.pieces!.map(piece => piece.text)).toEqual(['Release', 'Ana', 'Sun']);
    expect(entry.pieces!.every(piece => typeof piece.nodeId === 'string')).toBe(true);
  });

  it('reading a change by any of its ids returns the whole change', async () => {
    const s = await open(CASES['c08 two inserted paragraphs'].body());
    const second = idOf(s.xml(), 'New two.');
    const read = s.parser.readPackageRevision(second);
    expect(read.ambiguous).toBe(false);
    expect(read.group).toHaveLength(1);
    expect(read.group[0].fullText).toBe('New one.\nNew two.');
  });
});

describe('any id of a change resolves the whole change, as Accept and Reject do in Word', () => {
  it('rejecting the text of one cell of an inserted row removes the row', async () => {
    const s = await open(CASES['c01 inserted row'].body());
    const res = await s.run({ operation: 'reject', ids: [idOf(s.xml(), 'Release')] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.rows()).toBe(2);
    expect(s.list().total).toBe(0);
    expect(res.revisionResolution?.resolved).toBe(1);
    expect(res.revisionResolution?.resolvedIds).toHaveLength(7);
    expect(res.revisionsPending).toBe(0);
  });

  it('two inserted rows that follow each other go together (Word: 1 change)', async () => {
    const s = await open(CASES['c06 two inserted rows'].body());
    await s.run({ operation: 'reject', ids: [idOf(s.xml(), 'Mei')] });
    expect(s.rows()).toBe(2);
    expect(s.list().total).toBe(0);
  });

  it('accepting an inserted row accepts a later edit by the same author inside it', async () => {
    const s = await open(CASES['c04 inserted row with a later edit by the same author'].body());
    await s.run({ operation: 'accept', ids: [idOf(s.xml(), 'Sun')] });
    expect(s.list().total).toBe(0);
    expect(s.xml()).toContain('Ana</w:t></w:r><w:r><w:t xml:space="preserve"> and Raj');
  });

  it('another author\'s edit inside an inserted row stays pending when the row is accepted, and goes when it is rejected', async () => {
    const accepted = await open(CASES['c03 inserted row with another author\'s edit inside'].body());
    await accepted.run({ operation: 'accept', ids: [idOf(accepted.xml(), 'Release')] });
    expect(accepted.list().revisions.map(e => [e.author, e.text])).toEqual([[B, ' and Raj']]);
    const rejected = await open(CASES['c03 inserted row with another author\'s edit inside'].body());
    const res = await rejected.run({ operation: 'reject', ids: [idOf(rejected.xml(), 'Release')] });
    expect(rejected.rows()).toBe(2);
    expect(rejected.list().total).toBe(0);
    expect(res.revisionResolution?.resolved).toBe(2);
  });

  it('accepting a deleted row removes the other author\'s insertion inside it; rejecting it keeps that insertion pending', async () => {
    const accepted = await open(CASES['c15 deleted row holding another author\'s insertion'].body());
    await accepted.run({ operation: 'accept', ids: [idOf(accepted.xml(), 'Build')] });
    expect(accepted.rows()).toBe(2);
    expect(accepted.list().total).toBe(0);
    const rejected = await open(CASES['c15 deleted row holding another author\'s insertion'].body());
    await rejected.run({ operation: 'reject', ids: [idOf(rejected.xml(), 'Build')] });
    expect(rejected.rows()).toBe(3);
    expect(rejected.list().revisions.map(e => [e.author, e.text])).toEqual([[B, 'Thu ']]);
  });

  it('the second paragraph of an inserted pair brings the first with it', async () => {
    const s = await open(CASES['c08 two inserted paragraphs'].body());
    await s.run({ operation: 'reject', ids: [idOf(s.xml(), 'New two.')] });
    expect(s.xml()).not.toContain('New one.');
    expect(s.list().total).toBe(0);
  });

  it('an insertion made at two times by one author is accepted at once', async () => {
    const s = await open(CASES['c10 insertion by one author at two times'].body());
    await s.run({ operation: 'accept', ids: [idOf(s.xml(), ' two')] });
    expect(s.list().total).toBe(0);
    expect(s.xml()).not.toContain('<w:ins ');
  });

  it('a replacement stays two changes: the deletion and the insertion resolve apart', async () => {
    const s = await open(CASES['c11 replacement'].body());
    await s.run({ operation: 'accept', ids: [idOf(s.xml(), '120')] });
    expect(s.list().revisions.map(e => [e.kind, e.text])).toEqual([['del', '100']]);
  });
});

describe('target resolves only the revisions inside one paragraph, as selecting its text does in Word', () => {
  it('rejecting the text of one cell keeps the inserted row and its other cells', async () => {
    const s = await open(CASES['c01 inserted row'].body());
    const res = await s.run({ operation: 'reject', target: cellParagraphId(s, 'Release') });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.rows()).toBe(3);
    expect(s.xml()).not.toContain('Release');
    const [row] = s.list().revisions;
    expect(s.list().total).toBe(1);
    expect(row).toMatchObject({ scope: 'row', text: ' | Ana | Sun' });
    expect((await validateDocxBuffer(s.save())).ok).toBe(true);
  });

  it('accepting the text of one cell keeps the row pending as inserted', async () => {
    const s = await open(CASES['c01 inserted row'].body());
    const res = await s.run({ operation: 'accept', target: cellParagraphId(s, 'Release') });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.list().total).toBe(1);
    expect(s.xml()).toMatch(/<w:trPr><w:cantSplit\/><w:ins /);
    // Rejecting the row afterwards still removes all of it.
    await s.run({ operation: 'reject', ids: [s.list().revisions[0].id] });
    expect(s.rows()).toBe(2);
    expect(s.list().total).toBe(0);
  });

  it('accepting the deletion of one cell\'s text keeps the row pending as deleted', async () => {
    const s = await open(CASES['c02 deleted row'].body());
    const res = await s.run({ operation: 'accept', target: cellParagraphId(s, 'Build') });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.rows()).toBe(3);
    expect(s.xml()).not.toContain('Build');
    expect(s.list().total).toBe(1);
  });

  it('rejecting the last paragraph of a cell empties it and keeps it, as Word does', async () => {
    const s = await open(CASES['c05 inserted row with a two-paragraph cell'].body());
    const res = await s.run({ operation: 'reject', target: cellParagraphId(s, 'notes') });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.xml()).not.toContain('notes');
    expect(s.xml()).toContain('Release');
    expect(s.list().total).toBe(1);
    expect((await validateDocxBuffer(s.save())).ok).toBe(true);
  });

  it('one paragraph of an inserted pair can be rejected alone', async () => {
    const s = await open(CASES['c08 two inserted paragraphs'].body());
    const first = s.list().revisions[0];
    const res = await s.run({ operation: 'reject', target: first.pieces![0].nodeId });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.xml()).not.toContain('New one.');
    expect(s.list().revisions.map(e => e.text)).toEqual(['New two.']);
  });
});

describe('columns and moved-paragraph marks resolve as in Word', () => {
  const column = (s: Awaited<ReturnType<typeof open>>) => s.list().revisions.find(e => e.scope === 'column')!;

  it('accepting an inserted column accepts the text inserted in its cells', async () => {
    const s = await open(CASES['c13 inserted column'].body());
    const res = await s.run({ operation: 'accept', ids: [column(s).id] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.list().total).toBe(0);
    expect(res.revisionResolution?.resolved).toBe(3);
    expect(s.xml()).not.toMatch(/<w:(cellIns|ins) /);
  });

  it('rejecting an inserted column removes its cells with their text', async () => {
    const s = await open(CASES['c13 inserted column'].body());
    const res = await s.run({ operation: 'reject', ids: [column(s).id] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.list().total).toBe(0);
    expect(s.xml()).not.toContain('Note');
    expect((s.xml().match(/<w:tc>/g) ?? []).length).toBe(3);
  });

  it('the text of one cell resolves alone and the column stays pending, by id or by target', async () => {
    const byId = await open(CASES['c13 inserted column'].body());
    await byId.run({ operation: 'accept', ids: [idOf(byId.xml(), 'Note')] });
    expect(byId.list().total).toBe(2);
    const byTarget = await open(CASES['c13 inserted column'].body());
    const res = await byTarget.run({ operation: 'accept', target: cellParagraphId(byTarget, 'Note') });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(byTarget.list().total).toBe(2);
    expect(column(byTarget).ids).toHaveLength(6);
  });

  it('accepting a move whose ranges end inside the paragraphs leaves both paragraph marks pending', async () => {
    const s = await open(CASES['c36 move whose ranges end before the paragraph marks'].body());
    expect(s.list().revisions.map(e => [e.kind, e.text])).toEqual([['moveFrom', 'Move me.'], ['del', ''], ['moveTo', 'Move me.'], ['ins', '']]);
    const res = await s.run({ operation: 'accept', ids: [s.list().revisions[0].id] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.paragraphs()).toEqual(['Intro.', '', 'Middle.', 'Move me.', 'End.']);
    expect(s.list().revisions.map(e => e.kind)).toEqual(['del', 'ins']);
  });

  it('accepting such a paragraph mark alone joins the paragraphs and keeps the move pending', async () => {
    const s = await open(CASES['c36 move whose ranges end before the paragraph marks'].body());
    const mark = s.list().revisions.find(e => e.kind === 'del')!;
    const res = await s.run({ operation: 'accept', ids: [mark.id] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.paragraphs()).toEqual(['Intro.', 'Move me.Middle.', 'Move me.', 'End.']);
    expect(s.list().total).toBe(3);
    expect((await validateDocxBuffer(s.save())).ok).toBe(true);
  });

  it('a deleted paragraph mark is accepted alone even when the paragraph holds another author\'s insertion', async () => {
    const s = await open(p(ins('Added', B) + r(' text.'), mark('del', A)) + p(r('Next.')));
    const deleted = s.list().revisions.find(e => e.kind === 'del')!;
    const res = await s.run({ operation: 'accept', ids: [deleted.id] });
    expect(res.success, JSON.stringify(res.errors)).toBe(true);
    expect(s.paragraphs()).toEqual(['Added text.Next.']);
    expect(s.list().revisions.map(e => [e.kind, e.author, e.text])).toEqual([['ins', B, 'Added']]);
  });
});
