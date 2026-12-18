/** Things a first-time user ran into: a silent append, "not found" for a paragraph that is there, an id refused on a picture. */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';

async function withNote(): Promise<{ doc: Document; body: string; note: string }> {
  const doc = await Document.create();
  await doc.compose('Body text here.[^1]\n\n[^1]: Note words.');
  const body = (await doc.inspect()).split('\n').find((l) => l.includes('Body text'))!.split('|')[0].trim().replaceAll('"', '');
  const note = (await doc.search('Note words')).hits[0].paragraphId!;
  return { doc, body, note };
}

describe('offset past the end of a paragraph', () => {
  it('is refused with the length, and the end itself is taken', async () => {
    const { doc, body } = await withNote();
    await expect(doc.batch([{ action: 'footnote', anchor: body, text: 'far', offset: 500 }])).rejects.toThrow(/past the end of the paragraph, which has 15 characters/);
    await doc.batch([{ action: 'footnote', anchor: body, text: 'near', offset: 15 }]);
  });
});

describe('an operation that cannot reach into a note', () => {
  it('says so, not that the paragraph is missing', async () => {
    const { doc, note } = await withNote();
    for (const operation of [
      { action: 'equation', operation: 'insert', anchor: note, latex: 'x' },
      { action: 'footnote', anchor: note, text: 'a' },
      { action: 'field', operation: 'setLabel', anchor: note, kind: 'page', label: 'z' },
      { action: 'list', operation: 'create', listType: 'bullet', target: [note] },
    ]) {
      await expect(doc.batch([operation as never])).rejects.toThrow(/does not act on a footnote or endnote paragraph/);
    }
  });
});

describe('a picture with an id of its own', () => {
  it('can be named later in the same batch', async () => {
    const doc = await Document.create();
    const pixel = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
    await doc.batch([
      { action: 'image', operation: 'insert', anchor: 'end', fileData: pixel, id: 'pic' },
      { action: 'image', operation: 'setAltText', target: 'pic', altText: 'a dot' },
    ] as never);
    expect(await doc.inspect()).toContain('pic');
  });
});

describe('a note mark and a table', () => {
  const withTable = async (): Promise<Document> => {
    const doc = await Document.create();
    await doc.batch([{ action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['A'], rows: [['one']] } as never]);
    return doc;
  };

  it('goes into a cell by its address', async () => {
    for (const action of ['footnote', 'endnote']) {
      const doc = await withTable();
      await doc.batch([{ action, anchor: 'table:1:r2c1', text: 'in a cell' } as never]);
      const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
      expect(xml).toMatch(new RegExp(`<w:tbl>[\\s\\S]*<w:${action}Reference[\\s\\S]*</w:tbl>`));
      await doc.batch([{ action: 'table', operation: 'deleteRow', target: 'table:1', rowIndex: 2 } as never]);
      expect(new AdmZip(await doc.toBuffer()).readAsText(`word/${action}s.xml`)).not.toContain('in a cell');
    }
  });

  it('is refused on the table itself, by name', async () => {
    for (const action of ['footnote', 'endnote']) {
      const doc = await withTable();
      await expect(doc.batch([{ action, anchor: 'table:1', text: 'x' } as never])).rejects.toThrow(/is a table.*mark goes in a paragraph/);
    }
  });
});

describe('a note mark in a cell of composed Markdown', () => {
  const source = '| Name | Score |\n| --- | --- |\n| **base**[^a] model | \\(x\\) y[^b] |\n\n[^a]: first\n\n[^b]: second';

  it('is a note at that place, and exported Markdown composes again', async () => {
    const doc = await Document.create();
    await doc.compose(source);
    const xml = new AdmZip(await doc.toBuffer()).readAsText('word/document.xml');
    const cells = xml.split('<w:tc>').slice(1).map((c) => c.split('</w:tc>')[0]);
    expect(cells[2]).toMatch(/base<\/w:t>[\s\S]*footnoteReference[\s\S]*model<\/w:t>/);
    expect(cells[3]).toMatch(/<m:oMath[\s\S]*y<\/w:t>[\s\S]*footnoteReference/);
    expect(xml).not.toContain('[^');
    const again = await Document.create();
    await again.compose(await doc.toMarkdown());
    expect(await again.toMarkdown()).toBe(await doc.toMarkdown());
  });

  it('leaves a code span as it is, and refuses a mark without a note', async () => {
    const doc = await Document.create();
    await doc.compose('| A |\n| --- |\n| `[^x]`[^a] |\n\n[^a]: note');
    expect(await doc.toMarkdown()).toContain('`[^x]`[^1]');
    await expect((await Document.create()).compose('| A |\n| --- |\n| v[^none] |')).rejects.toThrow(/undefined footnote reference/);
  });
});
