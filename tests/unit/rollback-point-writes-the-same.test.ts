// A rollback point writes word/document.xml only when it is asked to. What it writes then is, byte for byte, what a
// package snapshot taken at the same moment holds, on files from Word and on documents made here.
import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { DocxParser, OperationEngine } from '@attentionform/astra-engine';
import { Document } from '../../packages/engine/src/index';

const FIXTURES = path.resolve(__dirname, '../fixtures');
const walk = (dir: string): string[] =>
  fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(dir, e.name)) : e.name.endsWith('.docx') ? [path.join(dir, e.name)] : []));

const open = async (bytes: Buffer) => {
  const parser = new DocxParser(bytes);
  const ast = await parser.getAST();
  return { parser, ast };
};
const listed = (snapshot: Map<string, Buffer>) => [...snapshot].map(([name, data]) => `${name} ${data.toString('base64')}`);

/** The point and the eager snapshot of one moment, compared after the document and its stored state have moved on. */
const compare = async (bytes: Buffer, label: string) => {
  const d = await open(bytes);
  const eager = listed(d.parser.capturePackageSnapshot());
  const point = d.parser.captureRollbackPoint();
  // Move on: an edit to the body, to the header and footer parts, and a build, as a dry run makes.
  const engine = new OperationEngine(d.ast, d.parser);
  await engine.executeBatch({ operations: [
    { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Later.' },
    { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Page {page} of {pages}' },
  ] as never });
  d.parser.rezip({ duplicateParaIds: 'renumber' });
  expect(listed(point.packageSnapshot()), label).toEqual(eager);
};

describe('a rollback point', () => {
  it('writes the same parts as a snapshot, on every test file that opens', async () => {
    let compared = 0;
    for (const file of walk(FIXTURES)) {
      const bytes = fs.readFileSync(file);
      try {
        await open(bytes);
      } catch {
        continue; // encrypted and broken fixtures
      }
      await compare(bytes, path.relative(FIXTURES, file));
      compared++;
    }
    expect(compared).toBeGreaterThan(80);
  }, 300000);

  it.each([
    ['a footer that counts pages', [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Page {page} of {pages}' }]],
    ['two page runs', [
      { action: 'insert', type: 'sectionBreak', anchor: 'end', position: 'after' },
      { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Second run.' },
      { action: 'headerFooter', operation: 'set', targetType: 'footer', text: '{page}/{pages}' },
      { action: 'pageSetup', sectionIndex: 1, pageNumberStart: 1 },
    ]],
    ['a table and a picture', [
      { action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['a', 'b']] },
      { action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', width: 914400, height: 914400 },
    ]],
  ])('writes the same parts as a snapshot, on %s', async (label, operations) => {
    const doc = await Document.create({ markdown: 'Alpha.\n\nBeta.\n' });
    await doc.batch(operations as never);
    await compare(await doc.toBuffer(), label);
  });

  it('shares picture bytes with its copy of the block list, which no edit writes into', async () => {
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
    const doc = await Document.create({ markdown: 'Alpha.\n' });
    await doc.batch([{ action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: png, width: 914400, height: 914400 }] as never);
    const d = await open(await doc.toBuffer());
    const held = Object.values(d.ast.mediaFiles).map((buf) => [buf as Buffer, Buffer.from(buf as Buffer)] as const);
    expect(held.length).toBeGreaterThan(0);
    const engine = new OperationEngine(d.ast, d.parser);
    const picture = d.ast.sections.flatMap((s) => s.nodes).find((n) => n.metadata.hasImage)!.id;
    const other = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC';
    for (const operation of [
      { action: 'image', operation: 'resize', target: picture, width: 457200, height: 457200 },
      { action: 'image', operation: 'replace', target: picture, fileData: other },
      { action: 'delete', target: picture },
    ]) {
      const result = await engine.executeBatch({ operations: [operation] as never });
      expect(result.errors).toEqual([]);
    }
    for (const [live, copy] of held) expect(live.equals(copy)).toBe(true);
  });
});
