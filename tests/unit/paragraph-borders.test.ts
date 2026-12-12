/** Paragraph borders are published keys, with the distance to the text (C1). */
import { describe, it, expect } from 'vitest';
import { Document } from '../../packages/engine/src/index';
import { validateOperationStrict } from '../../packages/engine/src/internal';
import AdmZip from 'adm-zip';
import { inEveryLayer } from '../helpers/layers';

const paragraph = { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Cover title', id: 't' };
const borders = async (style: Record<string, unknown>): Promise<string> => {
  const doc = await Document.create();
  const result = await doc.batch([paragraph, { action: 'style', target: 't', ...style }] as never);
  expect(result.errors).toEqual([]);
  const xml = new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
  return /<w:pBdr>.*?<\/w:pBdr>/.exec(xml)![0];
};

describe('paragraph border keys', () => {
  it('are accepted flat and in properties, with the distance to the text in points', async () => {
    const flat = await borders({ borderBottom: { style: 'single', sz: 24, color: '1F4E79', space: 8 } });
    expect(flat).toBe('<w:pBdr><w:bottom w:val="single" w:sz="24" w:space="8" w:color="1F4E79"/></w:pBdr>');
    expect(await borders({ properties: { borderBottom: { style: 'single', sz: 24, color: '1F4E79', space: 8 } } })).toBe(flat);
  });

  it('default to a single line of 1.5 pt, 1 pt from the text', async () => {
    expect(await borders({ borderTop: {} })).toBe('<w:pBdr><w:top w:val="single" w:sz="12" w:space="1" w:color="CBD5E1"/></w:pBdr>');
  });

  it('a box has four sides in the order Word needs, and one side can differ', async () => {
    const box = await borders({ borderBox: { color: '000000' }, borderLeft: { sz: 48, color: 'FF0000' } });
    expect([...box.matchAll(/<w:(top|left|bottom|right) /g)].map((m) => m[1])).toEqual(['top', 'left', 'bottom', 'right']);
    expect(box).toContain('<w:left w:val="single" w:sz="48" w:space="1" w:color="FF0000"/>');
  });

  it('a box is written in that order, so nothing has to be repaired on saving', async () => {
    const doc = await Document.create();
    const result = await doc.batch([paragraph, { action: 'style', target: 't', borderBox: {} }] as never);
    expect(JSON.stringify(result)).not.toContain('pBdr');
  });

  it('none removes the line', async () => {
    expect(await borders({ borderBottom: { style: 'none' } })).toContain('<w:bottom w:val="nil"');
  });

  it('a value Word cannot hold, or a key that is not read, is refused with a remedy', () => {
    for (const [config, said] of [[{ style: 'wobbly' }, 'style'], [{ space: 40 }, 'space'], [{ space: 1.5 }, 'space'], [{ width: 2 }, 'width']] as const) {
      expect(() => validateOperationStrict({ action: 'style', target: 't', borderBottom: config } as never), JSON.stringify(config)).toThrow(new RegExp(said));
    }
  });

  it('are the same through the CLI, MCP, the toolkit and Document', async () => {
    const out = await inEveryLayer([paragraph, { action: 'style', target: 't', borderBottom: { sz: 24, color: '1F4E79', space: 8 } }]);
    expect(out.cli).toContain('w:space="8"');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
