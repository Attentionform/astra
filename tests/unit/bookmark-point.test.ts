/** A bookmark at a point: the start or the end of a block (C15). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const apply = async (operations: unknown[]): Promise<{ xml: string; errors: string }> => {
  const doc = await Document.create();
  let errors = '';
  try {
    await doc.batch(operations as never);
  } catch (err) {
    errors = (err as Error).message;
  }
  return { xml: new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8'), errors };
};
const two = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'First', id: 'a' },
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Last', id: 'z' },
];
const marks = [
  { action: 'bookmark', target: 'a', name: 'astra_body_start', at: 'start' },
  { action: 'bookmark', target: 'z', name: 'astra_body_end', at: 'end' },
];
/** The body as a row of marks and words. */
const row = (xml: string): string => [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/><w:bookmarkEnd w:id="\1"\/>|<w:t[^>]*>([^<]*)<\/w:t>/g)]
  .map((m) => (m[2] ? `[${m[2]}]` : m[3])).join(' ');

describe('bookmark at a point', () => {
  it('marks the start or the end of a paragraph without holding its text', async () => {
    const { xml, errors } = await apply([...two, ...marks]);
    expect(errors).toBe('');
    expect(row(xml)).toBe('[astra_body_start] First Last [astra_body_end]');
  });

  it('goes into the first or the last paragraph of a table', async () => {
    const { xml, errors } = await apply([
      { action: 'insert', type: 'table', anchor: 'end', rows: [['one', 'two']], id: 't' },
      { action: 'bookmark', target: 't', name: 'from', at: 'start' },
      { action: 'bookmark', target: 't', name: 'to', at: 'end' },
    ]);
    expect(errors).toBe('');
    expect(row(xml)).toBe('[from] one two [to]');
  });

  it('without at, a bookmark still holds the whole table', async () => {
    const { xml, errors } = await apply([
      { action: 'insert', type: 'table', anchor: 'end', rows: [['one']], id: 't' },
      { action: 'bookmark', target: 't', name: 'whole' },
    ]);
    expect(errors).toBe('');
    expect(xml).toMatch(/<w:tbl><w:bookmarkStart w:id="\d+" w:name="whole"\/>/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([...two, ...marks]);
    expect(row(out.cli)).toBe('[astra_body_start] First Last [astra_body_end]');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
