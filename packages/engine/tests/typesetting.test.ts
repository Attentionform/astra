/** What a printed paper sets: a fixed line height, hyphenation and its own marks for author notes. */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

const xmlOf = async (doc: Document, part = 'word/document.xml'): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText(part);

async function paragraph(): Promise<Document> {
  const doc = await Document.create();
  await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'Words.' } as never]);
  return doc;
}

describe('line spacing', () => {
  it.each([
    [{ lineSpacing: '12pt' }, 'w:line="240" w:lineRule="exact"'],
    [{ lineSpacing: '12pt', lineRule: 'atLeast' }, 'w:line="240" w:lineRule="atLeast"'],
    [{ lineSpacing: 300, lineRule: 'exact' }, 'w:line="300" w:lineRule="exact"'],
    [{ lineSpacing: 360 }, 'w:line="360" w:lineRule="auto"'],
  ])('%j', async (props, expected) => {
    const doc = await paragraph();
    await doc.batch([{ action: 'style', target: 'p', ...props } as never]);
    expect(await xmlOf(doc)).toContain(expected);
  });

  it('goes into a named style', async () => {
    const doc = await paragraph();
    await doc.batch([{ action: 'namedStyle', operation: 'create', styleName: 'Tight', properties: { lineSpacing: '11pt' } } as never]);
    expect(await xmlOf(doc, 'word/styles.xml')).toContain('w:line="220" w:lineRule="exact"');
  });

  it('refuses a rule without a spacing, and points counted in lines', async () => {
    const doc = await paragraph();
    await expect(doc.batch([{ action: 'style', target: 'p', lineRule: 'exact' } as never])).rejects.toThrow(/lineSpacing, which is not given/);
    await expect(doc.batch([{ action: 'style', target: 'p', lineSpacing: '12pt', lineRule: 'auto' } as never])).rejects.toThrow(/counts in lines/);
  });
});

describe('hyphenation', () => {
  it('is switched on and off for the document, and leaves the page alone', async () => {
    const doc = await paragraph();
    const before = await xmlOf(doc);
    await doc.batch([{ action: 'pageSetup', hyphenation: true } as never]);
    expect(await xmlOf(doc, 'word/settings.xml')).toContain('<w:autoHyphenation/>');
    expect(await xmlOf(doc)).toBe(before);
    await doc.batch([{ action: 'pageSetup', hyphenation: false } as never]);
    expect(await xmlOf(doc, 'word/settings.xml')).not.toContain('autoHyphenation');
  });
});

describe('a note mark of your own', () => {
  async function authored(): Promise<Document> {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'Ashish Vaswani and Noam Shazeer' } as never,
      { action: 'footnote', anchor: 'p', offset: 14, mark: '*', text: 'Equal contribution.' } as never,
      { action: 'footnote', anchor: 'p', mark: '†', text: 'Work done at Google.' } as never,
      { action: 'footnote', anchor: 'p', text: 'A numbered note.' } as never,
    ]);
    return doc;
  }

  it('stands beside the reference and at the start of the note, and is not part of the text', async () => {
    const doc = await authored();
    expect(await xmlOf(doc)).toMatch(/<w:footnoteReference w:id="1" w:customMarkFollows="1"\/><w:t>\*<\/w:t>/);
    const notes = await xmlOf(doc, 'word/footnotes.xml');
    expect(notes).toMatch(/<w:t>†<\/w:t><\/w:r>/);
    expect(notes.match(/<w:footnoteRef\/>/g)).toHaveLength(1);
    expect((await doc.search('Vaswani and Noam')).matches).toHaveLength(1);
    expect((await doc.search('Shazeer*')).matches).toHaveLength(0);
    expect(await doc.toMarkdown()).toContain('Ashish Vaswani[^1] and Noam Shazeer[^2][^3]');
    expect(await doc.toMarkdown()).toContain('[^1]: Equal contribution.');
  });

  it('stays through an edit of its paragraph and of its note', async () => {
    const doc = await authored();
    const note = (await doc.search('Work done')).matches[0].paragraphId!;
    await doc.batch([
      { action: 'replace', target: 'p', find: 'and Noam', text: '& Noam' } as never,
      { action: 'replace', target: note, find: 'Google', text: 'Brain' } as never,
      { action: 'style', target: 'p', match: 'Noam', bold: true } as never,
    ]);
    const xml = await xmlOf(doc);
    expect(xml.match(/w:customMarkFollows="1"\/><w:t>[*†]<\/w:t>/g)).toHaveLength(2);
    expect(await xmlOf(doc, 'word/footnotes.xml')).toMatch(/<w:t>†<\/w:t>[\s\S]*Brain/);
  });

  it('is what a citation of the note shows, and a mark with spaces is refused', async () => {
    const doc = await Document.create();
    await doc.batch([
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'p', text: 'Names' } as never,
      { action: 'footnote', anchor: 'p', mark: '‡', label: 'who', text: 'Note.' } as never,
      { action: 'insert', type: 'paragraph', anchor: 'end', id: 'q', text: 'See ' } as never,
      { action: 'field', operation: 'insertRef', anchor: 'q', kind: 'fn', label: 'who' } as never,
    ]);
    expect(await doc.toMarkdown()).toContain('See <sup>‡</sup>');
    await expect(doc.batch([{ action: 'footnote', anchor: 'p', mark: 'a b', text: 'x' } as never])).rejects.toThrow(/not a note mark/);
  });
});

describe('a formula alone in its place', () => {
  const anchored = /<\/m:oMath><w:r><w:t>\u200B<\/w:t><\/w:r>/g;

  it('has text beside it in a cell, so that Word keeps it where the column says', async () => {
    const doc = await Document.create();
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['A', 'B'], rows: [['\\(n^2\\)', 'cost \\(n\\)']], columnAlign: ['right', 'left'] } as never]);
    expect((await xmlOf(doc)).match(anchored)).toHaveLength(1);
    await doc.batch([{ action: 'table', operation: 'updateCell', target: 't', rowIndex: 2, colIndex: 2, text: '\\(m\\)' } as never]);
    expect((await xmlOf(doc)).match(anchored)).toHaveLength(2);
    expect(await doc.toMarkdown()).toContain('| \\(n^2\\) | \\(m\\) |');
    expect(await doc.toMarkdown()).not.toContain('\u200B');
    await doc.batch([{ action: 'table', operation: 'updateCell', target: 't', rowIndex: 2, colIndex: 2, text: 'none' } as never]);
    expect((await xmlOf(doc)).match(anchored)).toHaveLength(1);
  });

  it('is anchored in composed text too, and a display formula is not', async () => {
    const doc = await Document.create();
    await doc.compose('\\(a+b\\)\n\n$$\nc+d\n$$\n');
    const xml = await xmlOf(doc);
    expect(xml.match(anchored)).toHaveLength(1);
    expect(await doc.toMarkdown()).toContain('\\(a+b\\)');
  });
});

describe('a formula at the end of the text', () => {
  it.each(['\\(E=mc^2\\)', '$$\nE=mc^2\n$$'])('leaves Markdown that reads back with its footnotes: %s', async (formula) => {
    const doc = await Document.create();
    await doc.compose(`Words.[^a]\n\n${formula}\n\n[^a]: A note.`);
    const again = await Document.create();
    await again.compose(await doc.toMarkdown());
    expect(await again.toMarkdown()).toBe(await doc.toMarkdown());
  });
});
