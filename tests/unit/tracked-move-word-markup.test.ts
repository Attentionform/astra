/**
 * A tracked move is written the way Word writes its own (checked against a move Word recorded itself through COM,
 * 2026-12-10): the moved-away text stays in w:t inside w:moveFrom, and each range end follows its paragraph, so the
 * range takes in the paragraph mark. Word refused a file with w:delText inside w:moveFrom as corrupted, and with the
 * range end inside the paragraph it read the paragraph marks as a plain deletion and insertion (4 changes, not 2).
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { makeDocx } from '../helpers/make-docx';

const P = (id: string, text: string) => `<w:p w14:paraId="${id}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:t>${text}</w:t></w:r></w:p>`;

async function session(paragraphs = 4) {
  const words = ['Intro paragraph.', 'Move me please.', 'Middle paragraph.', 'End paragraph.', 'Fifth paragraph.', 'Sixth paragraph.'];
  const body = words.slice(0, paragraphs).map((text, i) => P(`1000000${i + 1}`, text)).join('');
  const parser = new DocxParser(makeDocx({ body, settings: '<w:trackRevisions/>' }));
  const ast: any = await parser.getAST();
  ast.settings.trackChanges = true;
  ast.settings.defaultAuthor = 'Reviewer';
  const engine = new OperationEngine(ast, parser);
  const ids = ast.sections[0].nodes.map((n: any) => n.id as string);
  const save = () => parser.rezip(ast);
  const xml = () => new AdmZip(save()).readAsText('word/document.xml');
  return { engine, ids, save, xml, parser, ast };
}

const bodyText = (xml: string) =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''));

describe('tracked move: the markup Word writes', () => {
  it('keeps the moved-away text in w:t and ends each range after its paragraph', async () => {
    const s = await session();
    const r = await s.engine.executeBatch({ operations: [{ action: 'move', target: s.ids[1], anchor: s.ids[2], position: 'after' }] } as any);
    expect(r.success).toBe(true);
    const xml = s.xml();
    const from = xml.match(/<w:moveFrom [^>]*[^/]>([\s\S]*?)<\/w:moveFrom>/)![1];
    expect(from).toContain('<w:t>Move me please.</w:t>');
    expect(from).not.toContain('delText');
    expect(xml).toMatch(/<\/w:moveFrom><\/w:p><w:moveFromRangeEnd w:id="\d+"\/>/);
    expect(xml).toMatch(/<\/w:moveTo><\/w:p><w:moveToRangeEnd w:id="\d+"\/>/);
    expect((await validateDocxBuffer(s.save())).ok).toBe(true);
  });

  it('the moved paragraph reads once, at its new place, before and after a save', async () => {
    const s = await session();
    await s.engine.executeBatch({ operations: [{ action: 'move', target: s.ids[1], anchor: s.ids[2], position: 'after' }] } as any);
    const reopened = new DocxParser(s.save());
    const ast: any = await reopened.getAST();
    expect(ast.sections[0].nodes.map((n: any) => n.metadata.text)).toEqual(['Intro paragraph.', '', 'Middle paragraph.', 'Move me please.', 'End paragraph.']);
  });

  it('gives a new version to each block that rejecting the move changes, also one whose id it changes', async () => {
    const s = await session();
    await s.engine.executeBatch({ operations: [{ action: 'move', target: s.ids[1], anchor: s.ids[2], position: 'after' }] } as any);
    const all = () => s.ast.sections.flatMap((section: any) => section.nodes);
    const written = (node: any) => new XMLSerializer().serializeToString(node.xml);
    // The blocks are found again by their XML element: accept and reject rebuild the list, and a block's id can change.
    const before = new Map<unknown, { version: number; xml: string }>(all().map((node: any) => [node.xml, { version: node.version, xml: written(node) }]));
    const r = await s.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'reject', ids: [s.parser.listPackageRevisions().revisions[0].id] }] } as any);
    expect(r.success, JSON.stringify(r.errors)).toBe(true);
    const changed = all().filter((node: any) => before.has(node.xml) && before.get(node.xml)!.xml !== written(node));
    expect(changed.length).toBeGreaterThan(0);
    expect(changed.filter((node: any) => node.version <= before.get(node.xml)!.version).map((node: any) => node.id)).toEqual([]);
  });

  it('gives a paragraph back its id when the move is rejected, with a version no one has seen', async () => {
    for (const reject of ['reject', 'rejectAll'] as const) {
      const s = await session();
      const all = () => s.ast.sections.flatMap((section: any) => section.nodes);
      const start = all().map((node: any) => [node.id, node.metadata.text]);
      await s.engine.executeBatch({ operations: [{ action: 'move', target: [s.ids[0], s.ids[1]], anchor: s.ids[3], position: 'after' }] } as any);
      const held = new Map<string, number>(all().map((node: any) => [node.id, node.version]));
      const ids = reject === 'reject' ? [s.parser.listPackageRevisions().revisions[0].id] : undefined;
      const r = await s.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: reject, ...(ids ? { ids } : {}) }] } as any);
      expect(r.success, JSON.stringify(r.errors)).toBe(true);
      expect(all().map((node: any) => [node.id, node.metadata.text])).toEqual(start);
      for (const id of [s.ids[0], s.ids[1]]) expect(all().find((node: any) => node.id === id)!.version).toBeGreaterThan(held.get(id)!);
    }
  });

  it('leaves the model with the ids of the file after several moves are rejected, in this session and after reopening', async () => {
    for (const reopen of [false, true]) {
      let s = await session(6);
      const all = () => s.ast.sections.flatMap((section: any) => section.nodes);
      const start = all().map((node: any) => [node.id, node.metadata.text]);
      for (const target of [[s.ids[0], s.ids[2]], [s.ids[1]]]) {
        const moved = await s.engine.executeBatch({ operations: [{ action: 'move', target, anchor: s.ids[5], position: 'after' }] } as any);
        expect(moved.success, JSON.stringify(moved.errors)).toBe(true);
      }
      if (reopen) {
        const parser = new DocxParser(s.parser.rezip());
        const ast = parser.readAST();
        s = { ...s, parser, ast, engine: new OperationEngine(ast, parser) };
      }
      const r = await s.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: 'rejectAll' }] } as any);
      expect(r.success, JSON.stringify(r.errors)).toBe(true);
      for (const [id] of start) expect(r.revisionResolution?.removedNodeIds ?? [], `reopen ${reopen}`).not.toContain(id);
      expect(all().map((node: any) => [node.id, node.metadata.text])).toEqual(start);
      expect(new DocxParser(s.parser.rezip()).readAST().sections.flatMap((section) => section.nodes).map((node) => [node.id, node.metadata.text])).toEqual(start);
    }
  });

  it('accepting and rejecting the move by id leave one copy of the paragraph and no markers', async () => {
    for (const mode of ['accept', 'reject'] as const) {
      const s = await session();
      const moved = await s.engine.executeBatch({ operations: [{ action: 'move', target: s.ids[1], anchor: s.ids[2], position: 'after' }] } as any);
      const id = (moved as any).results?.[0]?.revisionIds?.[0] ?? s.parser.listPackageRevisions().revisions[0].id;
      const r = await s.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: mode, ids: [id] }] } as any);
      expect(r.success, JSON.stringify(r.errors)).toBe(true);
      const xml = s.xml();
      expect(xml).not.toMatch(/<w:move(?:From|To)/);
      expect(bodyText(xml).filter(Boolean)).toEqual(mode === 'accept'
        ? ['Intro paragraph.', 'Middle paragraph.', 'Move me please.', 'End paragraph.']
        : ['Intro paragraph.', 'Move me please.', 'Middle paragraph.', 'End paragraph.']);
      expect((await validateDocxBuffer(s.save())).ok).toBe(true);
    }
  });

  it('paragraphs that follow each other move as one block: one pair of ranges with one name, as Word cuts and pastes them', async () => {
    const s = await session();
    const r = await s.engine.executeBatch({ operations: [{ action: 'move', target: [s.ids[0], s.ids[1]], anchor: s.ids[3], position: 'after' }] } as any);
    expect(r.success).toBe(true);
    const xml = s.xml();
    const names = [...xml.matchAll(/<w:move(From|To)RangeStart [^>]*w:name="([^"]+)"/g)].map((m) => `${m[1]}:${m[2]}`);
    expect(names).toHaveLength(2);
    expect(new Set(names.map((n) => n.split(':')[1])).size).toBe(1);
    // The range starts in the first paragraph of the block and ends after the last one.
    expect(xml).toMatch(/<w:moveFromRangeStart [^>]*\/><w:moveFrom [^>]*[^/]><w:r><w:t>Intro paragraph\.<\/w:t>/);
    expect(xml).toMatch(/Move me please\.<\/w:t><\/w:r><\/w:moveFrom><\/w:p><w:moveFromRangeEnd w:id="\d+"\/>/);
    expect(xml).toMatch(/Move me please\.<\/w:t><\/w:r><\/w:moveTo><\/w:p><w:moveToRangeEnd w:id="\d+"\/>/);
    for (const mode of ['accept', 'reject'] as const) {
      const t = await session();
      await t.engine.executeBatch({ operations: [{ action: 'move', target: [t.ids[0], t.ids[1]], anchor: t.ids[3], position: 'after' }] } as any);
      const first = t.parser.listPackageRevisions().revisions[0].id;
      const done = await t.engine.executeBatch({ operations: [{ action: 'trackedChange', operation: mode, ids: [first] }] } as any);
      expect(done.success, JSON.stringify(done.errors)).toBe(true);
      expect(t.xml()).not.toMatch(/<w:move(?:From|To)/);
      expect(bodyText(t.xml()).filter(Boolean)).toEqual(mode === 'accept'
        ? ['Middle paragraph.', 'End paragraph.', 'Intro paragraph.', 'Move me please.']
        : ['Intro paragraph.', 'Move me please.', 'Middle paragraph.', 'End paragraph.']);
    }
  });

  it('targets that do not follow each other in the file move as separate blocks', async () => {
    const s = await session();
    await s.engine.executeBatch({ operations: [{ action: 'move', target: [s.ids[0], s.ids[2]], anchor: s.ids[3], position: 'after' }] } as any);
    const names = [...s.xml().matchAll(/<w:moveFromRangeStart [^>]*w:name="([^"]+)"/g)].map((m) => m[1]);
    expect(names).toHaveLength(2);
    expect(new Set(names).size).toBe(2);
    expect((await validateDocxBuffer(s.save())).ok).toBe(true);
  });
});
