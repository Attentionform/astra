import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWpu4wAAAABJRU5ErkJggg==';
const kinds = async (doc: Document) => (await doc.inspect()).split('\n').filter((l) => / \| /.test(l) && !l.startsWith('ID |') && !l.startsWith('---')).map((l) => l.split('|').at(-3)!.trim());

describe('a picture or chart placed before the first block', () => {
  it('goes first, with anchor start and with position before', async () => {
    for (const op of [
      { action: 'image', operation: 'insert', anchor: 'start', fileData: PNG },
      { action: 'chart', operation: 'insert', anchor: 'start', categories: ['a'], series: [{ name: 's', values: [1] }] },
    ]) {
      const doc = await Document.create();
      await doc.compose('First.\n\nSecond.\n');
      await doc.batch([op as never]);
      expect((await doc.inspect()).indexOf('First.')).toBeGreaterThan((await doc.inspect()).search(/\[(Image|Chart)\]/));
      expect(await kinds(doc)).toHaveLength(3);
      const again = await Document.open(await doc.toBuffer());
      expect((await again.inspect()).indexOf('First.')).toBeGreaterThan((await again.inspect()).search(/\[(Image|Chart)\]/));
    }
  });
});

describe('find across a formula', () => {
  const made = async () => {
    const doc = await Document.create();
    await doc.compose('The matrix \\(Q\\) is square.\n');
    return doc;
  };
  const edit = (find: string, text: string, extra = {}) => ({ action: 'replace', target: 'document', find, text, ...extra }) as never;

  it('changes the words around a formula that the new text keeps', async () => {
    for (const trackChanges of [false, true]) {
      const doc = await made();
      await doc.batch([edit('matrix \\(Q\\) is', 'array \\(Q\\) was', { trackChanges })]);
      expect(await doc.toMarkdown()).toContain('The array \\(Q\\) was square.');
    }
  });

  it('refuses to drop or change the formula, and leaves the paragraph as it was', async () => {
    for (const text of ['array is', 'array \\(R\\) is']) {
      const doc = await made();
      await expect(doc.batch([edit('matrix \\(Q\\) is', text)])).rejects.toThrow(/formula|equation|math/i);
      expect(await doc.toMarkdown()).toContain('The matrix \\(Q\\) is square.');
    }
  });
});

describe('where an outline list starts', () => {
  const overrides = async (start: number | string, target: 'all' | 'last') => {
    const doc = await Document.create();
    await doc.compose('# One\n\n## Two\n\n### Three\n');
    const ids = (await doc.inspect()).split('\n').filter((l) => /\| Heading\d \|/.test(l)).map((l) => l.split('|')[0].trim().replaceAll('"', ''));
    await doc.batch([{ action: 'list', operation: 'create', listType: 'outline', target: target === 'all' ? ids : [ids[2]], start } as never]);
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/numbering.xml');
    return Array.from(xml.matchAll(/w:startOverride w:val="(\d+)"/g), (m) => Number(m[1])).slice(-9, -6);
  };

  it('gives one number to the level of the first item, and a dotted one to each level', async () => {
    expect(await overrides(3, 'all')).toEqual([3, 1, 1]);
    expect(await overrides(4, 'last')).toEqual([1, 1, 4]);
    expect(await overrides('3.2.1', 'last')).toEqual([3, 2, 1]);
  });
});

describe('the total of a page number', () => {
  it('is the last page of the numbering, as {pages} is', async () => {
    const doc = await Document.create();
    await doc.compose('Body.\n');
    await doc.batch([
      { action: 'pageSetup', pageNumberStart: 4 } as never,
      { action: 'field', operation: 'insertPageNumber', target: 'footer' } as never,
    ]);
    const zip = new AdmZip(await doc.toBuffer());
    const footer = zip.getEntries().filter((e) => /footer\d*\.xml$/.test(e.entryName)).map((e) => zip.readAsText(e)).join('');
    expect(footer).toContain('PAGEREF _AstraEnd');
    expect(footer).not.toContain('NUMPAGES');
    expect(zip.readAsText('word/document.xml')).toContain('w:name="_AstraEnd"');
  });
});

describe('a section reference made before the headings are numbered', () => {
  it('shows the number once they are, and the text again when they are not', async () => {
    const doc = await Document.create();
    await doc.compose('# Plain {#sec:a}\n\nSee @sec:a now.\n');
    const heading = (await doc.inspect()).split('\n').find((l) => /\| Heading1 \|/.test(l))!.split('|')[0].trim().replaceAll('"', '');
    expect(await doc.toMarkdown()).toContain('See Plain now.');
    await doc.batch([{ action: 'list', operation: 'create', listType: 'outline', target: [heading] } as never]);
    expect(await doc.toMarkdown()).toContain('See 1 now.');
    await doc.batch([{ action: 'list', operation: 'remove', target: [heading] } as never]);
    expect(await doc.toMarkdown()).toContain('See Plain now.');
  });
});

describe('a formula in a composed footnote', () => {
  it('is an equation, written with \\( or, with dollarMath, with $', async () => {
    for (const [source, options] of [['A.[^1]\n\n[^1]: Scale \\(q \\cdot k\\) here.', {}], ['A.[^1]\n\n[^1]: Scale $q \\cdot k$ here.', { dollarMath: true }]] as const) {
      const doc = await Document.create();
      await doc.compose(source, options);
      const notes = new AdmZip(await doc.toBuffer()).readAsText('word/footnotes.xml');
      expect(notes).toContain('<m:oMath');
      expect(notes).not.toMatch(/\$|\\cdot/);
    }
  });
});
