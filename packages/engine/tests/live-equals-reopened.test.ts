import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, type Operation } from '../src';

// An agent reads blocks from the open document. The same file opened again must give the same text for every block.

const MARKDOWN = '# Report\n\nIntro text here with old words.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nLast paragraph.\n';

/** The text column of `inspect`, one entry per block. */
const texts = async (doc: Document): Promise<string[]> => (await doc.inspect()).split('\n').map((line) => line.split(' | '))
  .filter((cells) => cells.length > 5 && !/^(ID|---|>)/.test(cells[0]!)).map((cells) => cells[5]!);

const ids = async (doc: Document) => {
  const rows = (await doc.inspect()).split('\n').map((line) => line.split(' | '));
  return {
    body: rows.find((c) => /Intro text/.test(c[5] ?? ''))![0]!,
    table: rows.find((c) => (c[4] ?? '').startsWith('table:'))![0]!,
  };
};

type Ids = Awaited<ReturnType<typeof ids>>;

const CASES: [string, (at: Ids) => unknown[]][] = [
  ['a chart title', ({ body }) => [{ action: 'chart', operation: 'insert', anchor: body, position: 'after', chartType: 'column', title: 'Quarterly revenue', categories: ['Q1'], series: [{ name: 'S', values: [1] }] }]],
  ['a display equation', ({ body }) => [{ action: 'equation', operation: 'insert', anchor: body, position: 'after', latex: 'E = mc^2' }]],
  ['a new link', ({ body }) => [{ action: 'hyperlink', operation: 'insert', target: body, text: 'Project page', url: 'https://example.com' }]],
  ['a word count field', ({ body }) => [{ action: 'field', operation: 'insertWordCount', anchor: body, position: 'after' }]],
  ['a table of contents', ({ body }) => [{ action: 'field', operation: 'insertTOC', anchor: body, position: 'after', title: 'Contents', levels: 3 }]],
  ['a formula in a table cell', ({ table }) => [{ action: 'table', operation: 'updateCell', target: table, rowIndex: 2, colIndex: 1, text: 'area \\(x^2\\) here' }]],
  ['cells edited after a formula', ({ table }) => [{ action: 'table', operation: 'updateCell', target: table, rowIndex: 2, colIndex: 1, text: '\\(x^2\\)' }, { action: 'table', operation: 'setCellShading', target: table, rowIndex: 2, colIndex: 1, fill: 'FFF2CC' }]],
  ['a tracked delete', ({ body }) => [{ action: 'trackedChange', operation: 'delete', target: body, text: 'old words', author: 'R' }]],
  ['a tracked insert', ({ body }) => [{ action: 'trackedChange', operation: 'insert', target: body, text: ' Added.', author: 'R' }]],
  ['a footnote', ({ body }) => [{ action: 'footnote', operation: 'insert', anchor: body, text: 'A note.' }]],
  ['a page break', ({ body }) => [{ action: 'insert', type: 'pageBreak', anchor: body, position: 'after' }]],
  ['hyphens and tabs', ({ body }) => [{ action: 'replace', target: body, text: '\u2011lead\ttab\nbreak\u00ad' }]],
  ['a list', ({ body }) => [{ action: 'list', operation: 'create', target: body, listType: 'bullet' }]],
];

describe('the text of a block is the same live and after reopening', () => {
  // Everything an agent reads about a block but its id and version: heading path, style, text and flags.
  it.each(CASES)('%s: the whole row', async (_name, operations) => {
    const doc = await Document.create({ markdown: MARKDOWN });
    await doc.batch(operations(await ids(doc)) as Operation[]);
    const rows = async (d: Document) => (await d.inspect()).split('\n').map((l) => l.split(' | ')).filter((c) => c.length > 5 && !/^(ID|---|>)/.test(c[0]!)).map((c) => c.slice(2).join(' | '));
    expect(await rows(doc)).toEqual(await rows(await Document.open(await doc.toBuffer())));
  });

  it.each(CASES)('%s: word count and search', async (_name, operations) => {
    const doc = await Document.create({ markdown: MARKDOWN });
    await doc.batch(operations(await ids(doc)) as Operation[]);
    const reopened = await Document.open(await doc.toBuffer());
    expect((await doc.stats()).words).toBe((await reopened.stats()).words);
    for (const word of ['Quarterly', 'mc', 'Project', 'old', 'Added', 'note']) {
      const found = async (d: Document) => (await d.search(word)).hits.length;
      expect(await found(doc), word).toBe(await found(reopened));
    }
  });

  it.each(CASES)('%s: Markdown export', async (_name, operations) => {
    const doc = await Document.create({ markdown: MARKDOWN });
    await doc.batch(operations(await ids(doc)) as Operation[]);
    const live = await doc.toMarkdown();
    expect(live).toEqual(await (await Document.open(await doc.toBuffer())).toMarkdown());
  });

  it.each(CASES)('%s', async (_name, operations) => {
    const doc = await Document.create({ markdown: MARKDOWN });
    await doc.batch(operations(await ids(doc)) as Operation[]);
    const live = await texts(doc);
    const reopened = await Document.open(await doc.toBuffer());
    expect(live).toEqual(await texts(reopened));
  });

  it('task list items composed from Markdown', async () => {
    const doc = await Document.create({ markdown: 'Body.\n\n- [x] done\n- [ ] open\n' });
    const live = await texts(doc);
    expect(live).toEqual(await texts(await Document.open(await doc.toBuffer())));
  });

  // The stored result is what Word shows until the reader updates the fields, so it is never the name of the field.
  it('a new page number and word count field hold a number', async () => {
    const doc = await Document.create({ markdown: 'One two three four five.\n' });
    const first = (await doc.inspect()).split('\n').map((l) => l.split(' | ')).find((c) => /One two/.test(c[5] ?? ''))![0]!;
    await doc.batch([
      { action: 'field', operation: 'insertWordCount', anchor: first, position: 'after' },
      { action: 'field', operation: 'insertPageNumber', anchor: first, position: 'after' },
    ] as Operation[]);
    expect(await texts(doc)).toEqual(['One two three four five.', '1', '5']);
  });

  it('a word count in a footer holds the count, and Word is asked to update it', async () => {
    const doc = await Document.create({ markdown: 'One two three four five.\n' });
    await doc.batch([{ action: 'field', operation: 'insertWordCount', target: 'footer' }] as Operation[]);
    const footer = new AdmZip(Buffer.from(await doc.toBuffer())).readAsText('word/footer1.xml');
    expect(footer).toMatch(/w:fldCharType="begin" w:dirty="true".*NUMWORDS.*w:fldCharType="separate".*<w:t[^>]*>5<\/w:t>.*w:fldCharType="end"/);
  });

  it('a chart and an equation read as their words', async () => {
    const doc = await Document.create({ markdown: MARKDOWN });
    const { body } = await ids(doc);
    await doc.batch([
      { action: 'chart', operation: 'insert', anchor: body, position: 'after', chartType: 'column', title: 'Quarterly revenue', categories: ['Q1'], series: [{ name: 'S', values: [1] }] },
      { action: 'equation', operation: 'insert', anchor: body, position: 'after', latex: 'E = mc^2' },
    ] as Operation[]);
    const shown = (await texts(await Document.open(await doc.toBuffer()))).join('\n');
    expect(shown).toContain('Quarterly revenue');
    expect(shown).toContain('mc^');
  });
});
