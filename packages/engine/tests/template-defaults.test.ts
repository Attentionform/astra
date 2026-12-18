import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';
import { CONTENTS_PLACEHOLDER } from '../src/templates/lib';

// What a person gets from a built-in template before they change anything: a header or footer without a section number lands on the pages
// that show it, the contents are filled, and the header shows the title place of the cover.

const parts = async (doc: Document) => {
  const zip = new AdmZip(await doc.toBuffer());
  return (name: string): string => (zip.getEntry(name) ? zip.readAsText(name) : '');
};
const textOf = (xml: string): string => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');

/** The text of the header or footer of each section, or null where the section has none of its own. */
const perSection = async (doc: Document, kind: 'header' | 'footer', pageType = 'default'): Promise<Array<string | null>> => {
  const read = await parts(doc);
  const rels = read('word/_rels/document.xml.rels');
  return [...read('word/document.xml').matchAll(/<w:sectPr[\s>].*?<\/w:sectPr>/gs)].map(([sectPr]) => {
    const ref = [...sectPr.matchAll(new RegExp(`<w:${kind}Reference [^>]*/>`, 'g'))].map((m) => m[0]).find((r) => r.includes(`w:type="${pageType}"`));
    if (!ref) return null;
    const id = /r:id="([^"]+)"/.exec(ref)![1];
    const target = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*/>`).exec(rels)![0].match(/Target="([^"]+)"/)![1];
    return textOf(read(`word/${target.replace(/^\/?word\//, '')}`));
  });
};

/** Three sections, each with its own footer. */
const threeSections = async (): Promise<Document> => {
  const doc = await Document.create({ markdown: 'One.\n\nTwo.\n\nThree.' });
  const idOf = async (pattern: RegExp): Promise<string> =>
    (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? '') && pattern.test(c.slice(4).join('|')))![0];
  await doc.batch([{ action: 'insert', type: 'sectionBreak', anchor: await idOf(/One/), position: 'after' }]);
  await doc.batch([{ action: 'insert', type: 'sectionBreak', anchor: await idOf(/Two/), position: 'after' }]);
  for (const sectionIndex of [1, 2, 3]) await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex, text: `own ${sectionIndex}` }]);
  return doc;
};

describe('a header or footer without a section number', () => {
  it.each(['report', 'proposal'])('%s: the footer reaches the body pages and leaves the cover alone', async (template) => {
    const doc = await Document.create({ template });
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Confidential' }]);
    const footers = await perSection(doc, 'footer');
    expect(footers[0]).toBe('');
    expect(footers[1]).toBe('Confidential');
    expect((await doc.validate()).valid).toBe(true);
  });

  it('writes every section that has its own, and says which were replaced', async () => {
    const doc = await threeSections();
    const done = await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'All' }]);
    expect(await perSection(doc, 'footer')).toEqual(['All', 'All', 'All']);
    expect(done.warnings.join(' ')).toMatch(/sections 2, 3/);
    expect(done.warnings.join(' ')).toContain('sectionIndex');
  });

  it('with a section number writes that section only', async () => {
    const doc = await threeSections();
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', sectionIndex: 2, text: 'Middle' }]);
    expect(await perSection(doc, 'footer')).toEqual(['own 1', 'Middle', 'own 3']);
  });

  it('removes from every section', async () => {
    const doc = await threeSections();
    await doc.batch([{ action: 'headerFooter', operation: 'remove', targetType: 'footer' }]);
    expect(await perSection(doc, 'footer')).toEqual([null, null, null]);
  });

  it('keeps a first-page header on the first section', async () => {
    const doc = await threeSections();
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', pageType: 'first', text: 'Front' }]);
    expect(await perSection(doc, 'header', 'first')).toEqual(['Front', null, null]);
  });

  it('puts a table and a page number after the cover too, under an address that works', async () => {
    const doc = await Document.create({ template: 'report' });
    await doc.batch([{ action: 'insert', type: 'table', target: 'header', rows: [['Cell']] }]);
    await doc.batch([{ action: 'replace', target: 'header:table:1:r1c1', text: 'Changed' }]);
    await doc.batch([{ action: 'field', operation: 'insertPageNumber', target: 'footer' }]);
    const headers = await perSection(doc, 'header');
    expect(headers[0]).toBe('');
    expect(headers[1]).toContain('Changed');
    expect((await perSection(doc, 'footer'))[0]).toBe('');
    expect((await doc.validate()).valid).toBe(true);
  });
});

describe('the Contents page of a new document from a template', () => {
  it.each(['report', 'proposal'])('%s: lists the headings of the template with their pages', async (template) => {
    const doc = await Document.create({ template });
    const xml = (await parts(doc))('word/document.xml');
    expect(xml).not.toContain(CONTENTS_PLACEHOLDER);
    const entries = [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map((m) => m[0]).filter((p) => /w:pStyle w:val="TOC[123]"/.test(p)).map(textOf);
    expect(entries.length).toBeGreaterThan(2);
    for (const entry of entries) expect(entry).toMatch(/[2-9]$/);
    expect((await doc.validate()).valid).toBe(true);
  });

  it('is built again from the text that compose writes', async () => {
    const doc = await Document.create({ template: 'report', markdown: '# Review\n\n## Results\n\nText.\n\n## Outlook\n\nText.\n' });
    const xml = (await parts(doc))('word/document.xml');
    expect(textOf(xml)).toContain('Outlook');
    expect(textOf(xml)).not.toContain('Recommendations');
    expect((textOf(xml).match(/Contents/g) ?? []).length).toBe(1);
  });

  it('waits for Word when the composed text has no heading', async () => {
    const doc = await Document.create({ template: 'report', markdown: 'Only a paragraph.\n' });
    const xml = (await parts(doc))('word/document.xml');
    expect(xml).toContain(CONTENTS_PLACEHOLDER);
    expect(textOf(xml)).not.toContain('Recommendations');
  });
});

describe('{title} in a header of a new document', () => {
  const headerXml = async (doc: Document): Promise<string> => {
    const zip = new AdmZip(await doc.toBuffer());
    return zip.getEntries().filter((e) => /^word\/header\d*\.xml$/.test(e.entryName)).map((e) => zip.readAsText(e)).join('');
  };

  it.each([['report', '[Report title]'], ['proposal', '[Proposal title]'], ['technical-spec', '[Service name]'], ['novel', '[Title]']])(
    '%s: shows the title place until it is filled, then the title', async (template, place) => {
      const doc = await Document.create({ template });
      expect(await headerXml(doc)).toContain('STYLEREF "Document Title"');
      expect(textOf(await headerXml(doc))).toContain(place);
      await doc.batch([{ action: 'fill', values: { title: 'Northern Depots' } }]);
      expect(textOf(await headerXml(doc))).toContain('Northern Depots');
      expect(textOf(await headerXml(doc))).not.toContain(place);
      expect((await doc.validate()).valid).toBe(true);
    });

  // A Word in another language translates the names of its built-in styles in field instructions, and never a custom name.
  it('names no built-in style: a Title paragraph of a document of its own keeps the plain title field', async () => {
    const doc = await Document.create({ markdown: 'My own words.' });
    const first = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /^\d+$/.test(c[1] ?? ''))![0];
    await doc.batch([{ action: 'namedStyle', operation: 'apply', styleName: 'Title', target: first }]);
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: '{title}' }]);
    expect(await headerXml(doc)).not.toContain('STYLEREF');
    expect(await headerXml(doc)).toMatch(/> TITLE </);
  });

  it('stays the document title where there is one', async () => {
    const doc = await Document.create({ markdown: '# Heading\n\nText.' });
    await doc.batch([{ action: 'metadata', operation: 'setProperties', title: 'Property title' }]);
    await doc.batch([{ action: 'headerFooter', operation: 'set', targetType: 'header', text: '{title}' }]);
    expect(await headerXml(doc)).toMatch(/> TITLE </);
    expect(textOf(await headerXml(doc))).toBe('Property title');
  });
});
