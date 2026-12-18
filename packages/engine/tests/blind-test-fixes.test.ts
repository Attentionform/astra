/** Things a first-time user ran into: a silent append, "not found" for a paragraph that is there, an id refused on a picture. */
import { describe, it, expect } from 'vitest';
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
