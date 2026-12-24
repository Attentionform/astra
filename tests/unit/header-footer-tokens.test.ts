/** Header and footer text: tokens that become live fields, and tabs for left, centre and right (C9). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';
import { told } from '../helpers/advice';

const set = (text: string, more: Record<string, unknown> = {}): Record<string, unknown> => ({ action: 'headerFooter', operation: 'set', targetType: 'footer', text, ...more });
const part = async (operations: unknown[], name = 'footer'): Promise<{ xml: string; body: string; errors: string }> => {
  const doc = await Document.create();
  let errors = '';
  try {
    await doc.batch(operations as never);
  } catch (err) {
    errors = told(err);
  }
  const zip = new AdmZip(await doc.toBuffer());
  const entry = zip.getEntries().find((e) => new RegExp(`^word/${name}\\d*\\.xml$`).test(e.entryName));
  return { xml: entry?.getData().toString('utf8') ?? '', body: zip.getEntry('word/document.xml')!.getData().toString('utf8'), errors };
};
const instructions = (xml: string): string[] => [...xml.matchAll(/<w:instrText[^>]*> (.*?) <\/w:instrText>/g)].map((m) => m[1]);

describe('header and footer text', () => {
  it('turns the four tokens into fields, in any case, and writes other braces as they are', async () => {
    const { xml, body, errors } = await part([set('{title} {PAGE} {Pages} {date} {client}')]);
    expect(errors).toBe('');
    expect(instructions(xml)).toEqual(['TITLE', 'PAGE', 'PAGEREF _AstraEnd \\* ARABIC', 'CREATEDATE \\@ "d MMMM yyyy"']);
    expect(xml).toContain('{client}');
    expect(body).toContain('w:name="_AstraEnd"');
  });

  it('places left and right text with one tab, and left, centre and right with two', async () => {
    const two = await part([set('Draft\tPage {page}')]);
    expect(two.xml).toContain('<w:tab w:val="right" w:pos="9360"/>');
    expect(two.xml).not.toContain('w:val="center"');
    expect(two.xml).not.toContain('<w:jc ');
    const three = await part([set('{title}\tDraft\t{page}')]);
    expect(three.xml).toContain('<w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/>');
    expect((three.xml.match(/<w:r><w:tab\/><\/w:r>/g) ?? [])).toHaveLength(2);
  });

  it('takes the Footer style of the document', async () => {
    expect((await part([set('Confidential')])).xml).toContain('<w:pStyle w:val="Footer"/>');
  });

  it('writes the word Page as a word, with no fields of its own', async () => {
    const { xml } = await part([set('Page')]);
    expect(instructions(xml)).toEqual([]);
    expect(xml).toContain('>Page</w:t>');
  });

  it('numberFormat formats the page fields, and needs one in the text', async () => {
    expect(instructions((await part([set('{page} of {pages}', { numberFormat: 'lowerRoman' })])).xml)).toEqual(['PAGE \\* roman', 'PAGEREF _AstraEnd \\* roman']);
    expect((await part([set('Contents', { numberFormat: 'lowerRoman' })])).errors).toMatch(/E_VALIDATION.*\{page\}/);
  });

  it('refuses more than three parts, and alignment with tabs, with what to do', async () => {
    expect((await part([set('a\tb\tc\td')])).errors).toMatch(/E_VALIDATION.*left, centre and right/);
    expect((await part([set('a\tb', { alignment: 'center' })])).errors).toMatch(/E_VALIDATION.*alignment/);
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([set('{title}\t\tPage {page} of {pages}')]);
    expect(out.cli).toContain('w:name="_AstraEnd"');
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});

describe('numberFormat on a footer that is there', () => {
  it('keeps a page count made with the end bookmark', async () => {
    const doc = await Document.create({ template: 'report' });
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', numberFormat: 'upperRoman', sectionIndex: 2 }] as never);
    const zip = new AdmZip(await doc.toBuffer());
    const all = zip.getEntries().filter((e) => /^word\/footer\d+\.xml$/.test(e.entryName)).map((e) => e.getData().toString('utf8')).join('');
    expect(all).toContain('PAGEREF _AstraEnd \\* ROMAN');
  });
});

describe('a header or footer the document already has', () => {
  const footers = async (doc: Document): Promise<{ references: number; texts: string[] }> => {
    const zip = new AdmZip(await doc.toBuffer());
    const body = zip.getEntry('word/document.xml')!.getData().toString('utf8');
    const texts = zip.getEntries().filter((e) => /^word\/footer\d+\.xml$/.test(e.entryName))
      .map((e) => [...e.getData().toString('utf8').matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''));
    // The cover of the report has a footer of its own, one point high and empty, so that Word leaves the edge of the page free.
    return { references: [...body.matchAll(/<w:footerReference w:type="default"/g)].length, texts: texts.filter((t) => t !== '') };
  };
  const made = {
    'a new document from a template': () => Document.create({ template: 'report' }),
    'a document that is opened again': async () => Document.open(await (await Document.create({ template: 'report' })).toBuffer()),
  };
  for (const [name, make] of Object.entries(made)) {
    it(`is written over, not added a second time: ${name}`, async () => {
      const doc = await make();
      await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'New footer', sectionIndex: 2 }] as never);
      expect(await footers(doc)).toEqual({ references: 2, texts: ['New footer'] });
    });
  }
});
