/** A character style on inserted text, and on words of it (C5). */
import { describe, it, expect } from 'vitest';
import { told } from '../helpers/advice';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const apply = async (operations: unknown[]): Promise<{ xml: string; errors: string }> => {
  const doc = await Document.create();
  let errors = '';
  try {
    await doc.batch(operations as never);
  } catch (err) {
    errors = told(err);
  }
  const xml = new AdmZip(await doc.toBuffer()).getEntry('word/document.xml')!.getData().toString('utf8');
  return { xml, errors };
};
const strong = { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Important\nnotice', id: 'p', characterStyle: 'Strong' };

describe('characterStyle on inserted text', () => {
  it('goes on every run of the new paragraph', async () => {
    const { xml, errors } = await apply([strong]);
    expect(errors).toBe('');
    expect([...xml.matchAll(/<w:r><w:rPr><w:rStyle w:val="Strong"\/><\/w:rPr><w:t/g)]).toHaveLength(2);
  });

  it('is found by the name Word shows, and leaves no revision of its own in a tracked insert', async () => {
    const { xml, errors } = await apply([{ ...strong, characterStyle: 'strong', trackChanges: true }]);
    expect(errors).toBe('');
    expect(xml).toContain('<w:rStyle w:val="Strong"/>');
    expect(xml).toContain('<w:ins ');
    expect(xml).not.toContain('w:rPrChange');
  });

  it('refuses a style that is missing or is not a character style, and says which there are', async () => {
    for (const name of ['NoSuchStyle', 'Heading1']) {
      const { xml, errors } = await apply([{ ...strong, characterStyle: name }]);
      expect(errors, name).toMatch(/E_VALIDATION.*character style.*Strong/);
      expect(xml).not.toContain('Important');
    }
  });

  it('is refused on an insert that is not a paragraph of text', async () => {
    const { errors } = await apply([{ action: 'insert', type: 'divider', anchor: 'end', characterStyle: 'Strong' }]);
    expect(errors).toMatch(/E_VALIDATION.*characterStyle.*paragraph/);
  });

  it('words of a paragraph take one with namedStyle apply and match', async () => {
    const { xml, errors } = await apply([
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Client: Acme Ltd', id: 'c' },
      { action: 'namedStyle', operation: 'apply', styleName: 'Strong', target: 'c', match: 'Client:' },
    ]);
    expect(errors).toBe('');
    expect(xml).toContain('<w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>Client:</w:t></w:r>');
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([strong]);
    expect(out.cli).toContain('<w:rStyle w:val="Strong"/>');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
