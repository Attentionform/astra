/** `style` sets paragraph fill (C2), capitals and letter spacing (C3) and tab stops (C4). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const para: object = { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Cover label', id: 'p' };
const style = (more: object): object => ({ action: 'style', target: 'p', ...more });
async function made(operations: object[]): Promise<{ doc: Document; p: string }> {
  const doc = await Document.create();
  await doc.batch([para, ...operations] as never);
  const xml = new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
  return { doc, p: [...xml.matchAll(/<w:p[ >].*?<\/w:p>/g)].map((m) => m[0]).find((m) => m.includes('Cover'))! };
}

describe('design keys of style', () => {
  it('fills a paragraph and takes the fill off again', async () => {
    expect((await made([style({ fill: '1F3A5F' })])).p).toContain('<w:shd w:val="clear" w:color="auto" w:fill="1F3A5F"/>');
    expect((await made([style({ fill: '#1F3A5F' }), style({ fill: 'none' })])).p).not.toContain('w:shd');
  });

  it('sets capitals, small capitals and letter spacing on the runs', async () => {
    const { p } = await made([style({ caps: true, letterSpacing: '1.5pt' })]);
    expect(p).toContain('<w:caps/>');
    expect(p).toContain('<w:spacing w:val="30"/>');
    const small = (await made([style({ caps: true }), style({ smallCaps: true })])).p;
    expect(small).toContain('<w:smallCaps/>');
    expect(small).not.toContain('<w:caps/>');
    expect((await made([style({ caps: false, letterSpacing: -10 })])).p).toMatch(/<w:caps w:val="0"\/>.*<w:spacing w:val="-10"\/>/);
  });

  it('sets only the matched words', async () => {
    const { p } = await made([style({ match: 'label', smallCaps: true })]);
    expect(p.match(/<w:smallCaps\/>/g)).toHaveLength(1);
    expect(p).not.toContain('<w:pPr><w:shd');
  });

  it('sets the tab stops of a paragraph, in order, and replaces them', async () => {
    const stops = [{ position: '6in', align: 'right', leader: 'dot' }, { position: 1440 }];
    await expect(made([style({ tabStops: stops })])).rejects.toThrow(/E_VALIDATION/);
    const { p } = await made([style({ tabStops: [{ position: '432pt', align: 'right', leader: 'dot' }, { position: 1440 }] })]);
    expect(p).toContain('<w:tabs><w:tab w:val="left" w:pos="1440"/><w:tab w:val="right" w:leader="dot" w:pos="8640"/></w:tabs>');
    expect((await made([style({ tabStops: [{ position: 1440 }] }), style({ tabStops: [] })])).p).not.toContain('w:tabs');
  });

  it('keeps paragraph spacing apart from the letter spacing of the paragraph mark', async () => {
    const { p } = await made([style({ letterSpacing: 20 }), style({ spacingBefore: 240 })]);
    expect(p).toMatch(/<w:pPr>(?:(?!<w:rPr>).)*<w:spacing w:before="240"/);
    expect(p).not.toMatch(/<w:spacing w:val="20"[^>]*w:before/);
  });

  it('records them when tracked', async () => {
    const { p, doc } = await made([style({ fill: 'EEEEEE', caps: true, trackChanges: true })]);
    expect(p).toContain('w:pPrChange');
    expect(p).toContain('w:rPrChange');
    expect((await doc.validate()).valid).toBe(true);
    await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' }] as never);
    const back = new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
    expect(back).not.toContain('<w:shd');
    expect(back).not.toContain('<w:caps');
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([para, style({ fill: '1F3A5F', caps: true, letterSpacing: 10, tabStops: [{ position: 4320, align: 'center' }] })]);
    expect(out.cli).toContain('w:caps');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
