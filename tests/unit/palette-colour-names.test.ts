/** The guide's colour names work in every colour field, with and without a guide (C18). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, parseStyleGuide } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const guide = '# Acme\n\n## Palette\n- Primary: #7A1F1F\n- Accent: #146C43\n';
const operations: object[] = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Words', id: 'p' },
  { action: 'style', target: 'p', color: 'primary', fill: 'neutral-light', borderBottom: { color: 'Accent' } },
  { action: 'insert', type: 'table', anchor: 'end', headers: ['a'], rows: [['b']], headerFill: 'secondary', id: 't' },
  { action: 'table', target: 't', operation: 'setCellShading', rowIndex: 2, colIndex: 1, fill: 'neutral-dark', textColor: 'neutral-light' },
  { action: 'table', target: 't', operation: 'setBorder', color: 'primary' },
  { action: 'insert', type: 'divider', anchor: 'end', color: 'accent' },
  { action: 'pageBorder', color: 'primary' },
  { action: 'watermark', text: 'Draft', color: 'secondary' },
];
async function xml(styleGuide?: string): Promise<string> {
  const doc = await Document.create(styleGuide ? { engine: { styleGuide: parseStyleGuide(styleGuide).config } } as never : {});
  await doc.batch(operations as never);
  const zip = new AdmZip(await doc.toBuffer());
  return zip.getEntries().filter((e) => /^word\/(document|header\d*)\.xml$/.test(e.entryName)).map((e) => e.getData().toString('utf8')).join('');
}

describe('palette names as colours', () => {
  it('takes the colours of the default guide without one', async () => {
    const out = await xml();
    for (const hex of ['1E3A8A', 'F8FAFC', 'D97706', '0284C7', '1E293B']) expect(out, hex).toContain(hex);
    expect(out).not.toMatch(/="(primary|secondary|accent|neutral-dark|neutral-light)"/i);
  });

  it('takes the colours of the guide in use', async () => {
    const out = await xml(guide);
    expect(out).toContain('7A1F1F');
    expect(out).toContain('146C43');
    expect(out).not.toContain('1E3A8A');
  });

  it('refuses a name that is not one', async () => {
    const doc = await Document.create();
    await expect(doc.batch([{ action: 'insert', type: 'divider', anchor: 'end', color: 'tertiary' }] as never)).rejects.toThrow(/E_VALIDATION.*primary/s);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer(operations.slice(0, 2));
    expect(out.cli).toContain('1E3A8A');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
