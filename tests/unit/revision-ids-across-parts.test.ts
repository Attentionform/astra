/** Tracked edits in a header, a cell and the body each take their own revision ids. */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';

describe('revision ids', () => {
  it('are not used again after an edit that ran on a header or a cell', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Head words' },
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Body words', id: 'b' },
      { action: 'insert', type: 'table', anchor: 'end', rows: [['a', 'b']], id: 't' },
    ] as never);
    const header = ((await doc.search('Head')).matches[0] as { paragraphId: string }).paragraphId;
    for (const operation of [
      { action: 'replace', target: header, find: 'Head', text: 'Top' },
      { action: 'insert', type: 'paragraph', anchor: 't:r1c1', text: 'in cell' },
      { action: 'insert', type: 'table', target: 'footer', rows: [['x']] },
      { action: 'replace', target: 'b', find: 'Body', text: 'Main' },
    ]) await doc.batch([{ ...operation, trackChanges: true }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    const ids = zip.getEntries().filter((e) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(e.entryName))
      .flatMap((e) => [...e.getData().toString('utf8').matchAll(/<w:(?:ins|del|\w+Change)\b[^>]*?\bw:id="(\d+)"/g)].map((m) => m[1]));
    expect(ids.length).toBeGreaterThan(5);
    expect(ids).toEqual([...new Set(ids)]);
  });
});
