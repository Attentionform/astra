/** Things a first-time user ran into: a silent append, "not found" for a paragraph that is there, an id refused on a picture. */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../src/index';
import { withAdvice } from '../../../tests/helpers/advice';

async function withNote(): Promise<{ doc: Document; body: string; note: string }> {
  const doc = await Document.create();
  await doc.compose('Body text here.[^1]\n\n[^1]: Note words.');
  const body = (await doc.inspect()).split('\n').find((l) => l.includes('Body text'))!.split('|')[0].trim().replaceAll('"', '');
  const note = (await doc.search('Note words')).matches[0].paragraphId!;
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

const partOf = async (doc: Document, part = 'word/document.xml'): Promise<string> => new AdmZip(await doc.toBuffer()).readAsText(part);
const added = (text: string, id = 'p') => ({ action: 'insert', type: 'paragraph', anchor: 'end', id, text });
const table = { action: 'insert', type: 'table', anchor: 'end', id: 't', headers: ['A'], rows: [['1']] };

describe('keys and signs that a paragraph does not read', () => {
  it('refuses a colour or spacing on an inserted paragraph, which was dropped', async () => {
    const doc = await Document.create();
    await expect(doc.batch([{ ...added('x'), color: 'FF0000', spacingBefore: 720 } as never])).rejects.toThrow(/does not read color, spacingBefore/);
    await doc.batch([{ action: 'insert', type: 'divider', anchor: 'end', color: 'FF0000', spacingBefore: 120 } as never]);
  });

  it('warns that formula signs were written as typed', async () => {
    const doc = await Document.create();
    const inserted = await doc.batch([added('size \\(d_k\\) here') as never]);
    expect(inserted.warnings.join(' ')).toMatch(/formula signs as typed/);
    const replaced = await doc.batch([{ action: 'replace', target: 'p', text: 'costs $5 or $6' } as never]);
    expect(replaced.warnings.join(' ')).not.toMatch(/formula signs/);
  });

  it('says nothing of formulas that Markdown reads', async () => {
    const doc = await Document.create();
    const out = await doc.compose('A line with \\(x\\).[^1]\n\n[^1]: Here \\(d_k\\) scales.');
    expect(JSON.stringify(out)).not.toMatch(/formula signs/);
    expect(await partOf(doc, 'word/footnotes.xml')).toContain('<m:oMath');
  });
});

describe('a typed caption number that the field changes', () => {
  const caption = (captionText: string) => ({ action: 'table', operation: 'setCaption', target: 't', captionText, label: 'one' });

  it.each([['Table 3: Variations', /typed with number 3 and shows 1/], ['Table 1: Variations', undefined]])('%s', async (text, warning) => {
    const doc = await Document.create();
    await doc.batch([table as never]);
    const out = await doc.batch([caption(text as string) as never]);
    if (warning) expect(out.warnings.join(' ')).toMatch(warning);
    else expect(out.warnings.join(' ')).not.toMatch(/typed with number/);
    expect(await doc.toMarkdown()).toContain('Table 1: Variations');
  });
});

describe('a box or a background on some words', () => {
  it('goes on the words, not on the paragraph', async () => {
    const doc = await Document.create();
    await doc.batch([added('see [9] here') as never, { action: 'style', target: 'p', match: '9', borderBox: { color: '00FF00', sz: 8 }, fill: 'EEEEEE' } as never]);
    const xml = await partOf(doc);
    expect(xml).toMatch(/<w:rPr><w:bdr w:val="single" w:sz="8" w:space="0" w:color="00FF00"\/><w:shd [^>]*w:fill="EEEEEE"\/><\/w:rPr><w:t[^>]*>9</);
    expect(xml).not.toContain('<w:pBdr>');
  });
});

describe('remedies that name the way through', () => {
  it('a table made in the same batch has no number yet', async () => {
    const doc = await Document.create();
    await expect(withAdvice(doc.batch([table as never, { action: 'style', target: 'table:1', bold: true } as never]))).rejects.toThrow(/made in the same batch/);
  });

  it('a pattern that finds nothing says which signs are its own', async () => {
    const doc = await Document.create();
    await doc.batch([added('In row (E).') as never]);
    await expect(withAdvice(doc.batch([{ action: 'style', target: 'p', match: 'row (E)', regex: true, bold: true } as never]))).rejects.toThrow(/signs of the pattern/);
  });
});

describe('a heading numbering that starts inside a chapter', () => {
  const heading = (id: string, level: number) => ({ action: 'insert', type: 'paragraph', anchor: 'end', id, text: id, style: `Heading ${level}` });

  it('starts the levels above the item in its own definition, and a continued heading takes its level', async () => {
    const doc = await Document.create();
    await doc.batch([
      heading('h', 2) as never,
      { action: 'list', operation: 'create', target: 'h', listType: 'outline', start: '6.3' } as never,
      heading('c', 1) as never,
      { action: 'list', operation: 'continue', target: 'c', previousNodeId: 'h' } as never,
    ]);
    expect([...(await partOf(doc)).matchAll(/<w:ilvl w:val="(\d)"\/>/g)].map((m) => m[1])).toEqual(['1', '0']);
    const numbering = await partOf(doc, 'word/numbering.xml');
    const [, numId] = /<w:numId w:val="(\d+)"\/>/.exec(await partOf(doc))!;
    const abstractId = new RegExp(`<w:num [^>]*w:numId="${numId}"[^>]*><w:abstractNumId w:val="(\\d+)"`).exec(numbering)![1];
    const definition = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${abstractId}"[\\s\\S]*?</w:abstractNum>`).exec(numbering)![0];
    expect([...definition.matchAll(/<w:start w:val="(\d+)"\/>/g)].slice(0, 2).map((m) => m[1])).toEqual(['6', '1']);
  });
});
