/** A picture goes where it is asked on the page or inside the margins (C13). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { withAdvice } from '../helpers/advice';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const picture = (more: object = {}): object => ({ action: 'image', operation: 'insert', anchor: 'end', fileData: PNG, width: 914400, height: 914400, ...more });
const xml = async (doc: Document): Promise<string> => new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
const made = async (operations: object[]): Promise<Document> => {
  const doc = await Document.create();
  await doc.batch(operations as never);
  return doc;
};
const idOfPicture = async (doc: Document): Promise<string> => /^(\S+) \|.*\[IMG\]/m.exec((await doc.inspect()))![1];
const positions = (out: string): string[] => [...out.matchAll(/<wp:position([HV]) relativeFrom="(\w+)"><wp:(\w+)>([^<]+)</g)].map((m) => `${m[1]} ${m[2]} ${m[3]} ${m[4]}`);

describe('picture position', () => {
  it('places a new picture on the page or inside the margins', async () => {
    expect(positions(await xml(await made([picture({ x: '1in', y: '20mm', relativeTo: 'page' })])))).toEqual(['H page posOffset 914400', 'V page posOffset 720090']);
    expect(positions(await xml(await made([picture({ x: 'right', y: 'top' })])))).toEqual(['H margin align right', 'V margin align top']);
    expect(positions(await xml(await made([picture({ x: -91440, wrapMode: 'behindText' })])))).toEqual(['H margin posOffset -91440', 'V paragraph posOffset 0']);
  });

  it('places it as insert type image too', async () => {
    const doc = await made([{ action: 'insert', type: 'image', anchor: 'end', fileData: PNG, width: 914400, height: 914400, x: 'center', y: 0, relativeTo: 'page' }]);
    expect(positions(await xml(doc))).toEqual(['H page align center', 'V page posOffset 0']);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('moves a picture and keeps its wrap', async () => {
    const doc = await made([picture({ wrapMode: 'behindText', x: 0, y: 0 })]);
    await doc.batch([{ action: 'image', operation: 'reposition', target: await idOfPicture(doc), y: 'bottom', relativeTo: 'page' }] as never);
    const out = await xml(doc);
    expect(positions(out)).toEqual(['H margin posOffset 0', 'V page align bottom']);
    expect(out).toContain('behindDoc="1"');
    expect(out).toContain('<wp:wrapNone/>');
  });

  it('refuses a position that cannot be', async () => {
    await expect(made([picture({ x: 'top' })])).rejects.toThrow(/E_VALIDATION/);
    await expect(made([picture({ x: 0, wrapMode: 'inline' })])).rejects.toThrow(/E_VALIDATION.*inline/s);
    await expect(made([picture({ relativeTo: 'page' })])).rejects.toThrow(/E_VALIDATION.*x or y/s);
    await expect(made([picture({ x: '3 miles' })])).rejects.toThrow(/E_VALIDATION/);
    const doc = await made([picture()]);
    const target = await idOfPicture(doc);
    await expect(withAdvice(doc.batch([{ action: 'image', operation: 'resize', target, width: 500000, x: 'left' }] as never))).rejects.toThrow(/E_VALIDATION.*reposition/s);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([picture({ x: 'right', y: 'top', relativeTo: 'page' })]);
    expect(out.cli).toContain('wp:align');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
