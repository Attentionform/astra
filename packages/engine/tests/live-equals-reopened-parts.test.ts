/**
 * What an agent reads outside a block's text is the same live and after the file is saved and opened again: headers and footers, the
 * facts of a block, and section ids.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { Document, OperationEngine, ToonGenerator } from '../src/index';
import { writeSettings } from '../src/operations/settings-part';
import { readDocument } from '../src/read-document';

const MARKDOWN = '# Report\n\nIntro text.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nClosing text.\n';
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

type Ops = Parameters<Document['batch']>[0];
type Ids = { intro: string; table: string; closing: string };

async function start(): Promise<{ doc: Document; ids: Ids }> {
  const doc = await Document.create({ markdown: MARKDOWN });
  const nodes = doc.ast.sections[0].nodes;
  const id = (test: (text: string) => boolean): string => nodes.find((n) => test(n.metadata.text))!.id;
  return { doc, ids: { intro: id((t) => t === 'Intro text.'), table: nodes.find((n) => n.type === 'table')!.id, closing: id((t) => t === 'Closing text.') } };
}

async function run(doc: Document, operations: object[]): Promise<void> {
  const result = await doc.batch(operations as unknown as Ops);
  expect(result.errors).toEqual([]);
}

const reopen = async (doc: Document): Promise<Document> => Document.open(await doc.toBuffer());

const facts = (doc: Document): object[] => doc.ast.sections.flatMap((s) => s.nodes.map((n) => ({ type: n.type, ...JSON.parse(JSON.stringify(n.metadata)) })));

describe('headers and footers are the same live and after reopening', () => {
  const CASES: Array<[string, object[]]> = [
    ['a header', [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Draft' }]],
    ['a footer with page numbers', [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Page {page} of {pages}' }]],
    ['a changed footer', [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'First' }, { action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Second' }]],
    ['a removed footer', [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Gone' }, { action: 'headerFooter', operation: 'remove', targetType: 'footer' }]],
    ['a word count in a footer', [{ action: 'field', operation: 'insertWordCount', target: 'footer' }]],
  ];

  it.each(CASES)('%s: Markdown and HTML export', async (_name, operations) => {
    const { doc } = await start();
    await run(doc, operations);
    const reopened = await reopen(doc);
    expect(await doc.toMarkdown()).toBe(await reopened.toMarkdown());
    const texts = (d: Document): string[] => [...Object.values(d.ast.headers), ...Object.values(d.ast.footers)].map((part) => part.text ?? '').sort();
    expect(texts(doc)).toEqual(texts(reopened));
  });
});

describe('the facts of a block are the same live and after reopening', () => {
  const CASES: Array<[string, (ids: Ids) => object[]]> = [
    ['a callout with a theme that does not exist', ({ intro }) => [{ action: 'callout', anchor: intro, position: 'after', theme: 'info', title: 'Note', text: 'body' }]],
    ['a new table', ({ intro }) => [{ action: 'insert', anchor: intro, position: 'after', type: 'table', headers: ['C', 'D'], rows: [['3', '4']] }]],
    ['a row added to a table', ({ table }) => [{ action: 'table', operation: 'addRow', target: table }]],
    ['a list', ({ intro }) => [{ action: 'list', operation: 'create', target: intro, listType: 'bullet' }]],
    ['a list level changed', ({ intro }) => [{ action: 'list', operation: 'create', target: intro, listType: 'numbered' }, { action: 'list', operation: 'changeLevel', target: intro, level: 1 }]],
    ['a chart with a title', ({ intro }) => [{ action: 'chart', operation: 'insert', anchor: intro, position: 'after', chartType: 'column', title: 'Sales', categories: ['Q1'], series: [{ name: 'S', values: [1] }] }]],
    ['a table of contents', ({ intro }) => [{ action: 'field', operation: 'insertTOC', anchor: intro, position: 'before' }]],
    ['a picture', ({ intro }) => [{ action: 'image', operation: 'insert', anchor: intro, position: 'after', fileData: PNG, altText: 'dot' }]],
  ];

  it.each(CASES)('%s', async (_name, operations) => {
    const { doc, ids } = await start();
    await run(doc, operations(ids));
    expect(facts(doc)).toEqual(facts(await reopen(doc)));
  });

  it('a table says its size after it is opened', async () => {
    const reopened = await reopen((await start()).doc);
    expect(reopened.ast.sections[0].nodes.find((n) => n.type === 'table')!.metadata.tableDimensions).toEqual({ rows: 2, cols: 2 });
  });

  it('a contents list with estimated page numbers says so in the batch result', async () => {
    const { doc, ids } = await start();
    const result = await doc.batch([{ action: 'field', operation: 'insertTOC', anchor: ids.intro, position: 'before' } as never]);
    expect(result.warnings.join(' ')).toContain('page numbers are estimates');
  });
});

describe('an edit inside a header stays, and reads the same after reopening', () => {
  const paragraphIn = (doc: Document): string => doc.parser.getHeaderFooterParagraphIds().find((part) => part.part.includes('header'))!.ids[0]!;
  const headerTexts = (doc: Document): string => Object.values(doc.ast.headers).map((part) => part.text ?? '').join('|');

  const CASES: Array<[string, (header: string) => object, RegExp]> = [
    ['replacing its paragraph', (header) => ({ action: 'replace', target: header, text: 'Final copy' }), /Final copy/],
    ['replacing words in its paragraph', (header) => ({ action: 'replace', target: header, find: 'Draft', text: 'Approved' }), /Approved/],
    ['adding a page number', () => ({ action: 'field', operation: 'insertPageNumber', target: 'header' }), /Draft.*1/],
    ['adding a picture', () => ({ action: 'image', operation: 'insert', target: 'header', fileData: PNG, altText: 'dot' }), /Draft/],
    ['adding a table', () => ({ action: 'insert', type: 'table', target: 'header', rows: [['Left', 'Right']] }), /Left/],
    ['adding a watermark', () => ({ action: 'watermark', text: 'SECRET' }), /Draft/],
  ];

  it.each(CASES)('%s', async (_name, operation, expected) => {
    const { doc } = await start();
    await run(doc, [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Draft' }]);
    await run(doc, [operation(paragraphIn(doc))]);
    const reopened = await reopen(doc);
    expect(headerTexts(doc)).toMatch(expected);
    expect(headerTexts(doc)).toBe(headerTexts(reopened));
    expect(await doc.toMarkdown()).toBe(await reopened.toMarkdown());
  });
});

describe('a list made again keeps its level', () => {
  it('on a document that was opened from a file, as on the live one', async () => {
    const { doc, ids } = await start();
    await run(doc, [{ action: 'list', operation: 'create', target: ids.intro, listType: 'numbered', level: 3 }]);
    const reopened = await reopen(doc);
    // A composed block has a session id until the file is saved; afterwards its paragraph id names it.
    const savedIntro = reopened.ast.sections[0].nodes.find((n) => n.metadata.text === 'Intro text.')!.id;
    for (const [document, target] of [[doc, ids.intro], [reopened, savedIntro]] as const) {
      await run(document, [{ action: 'list', operation: 'create', target, listType: 'bullet' }]);
      expect(await document.inspect()).toContain('list:bullet:L3');
    }
  });
});

describe('different headers on even pages', () => {
  const settingOn = async (doc: Document): Promise<boolean> => (await reopen(doc)).ast.sectPrFlags!.evenAndOddHeaders;
  const even = (targetType: 'header' | 'footer', operation = 'set'): object => ({ action: 'headerFooter', operation, targetType, pageType: 'even', ...(operation === 'set' ? { text: 'Even page' } : {}) });

  it('writing an even-page header switches them on, so that Word shows it, and says what that does to the default ones', async () => {
    const { doc } = await start();
    await run(doc, [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Every page' }]);
    expect(doc.ast.sectPrFlags?.evenAndOddHeaders).toBe(false);
    const result = await doc.batch([even('header') as never]);
    expect(result.warnings.join(' ')).toContain('show on odd pages only');
    expect(doc.ast.sectPrFlags?.evenAndOddHeaders).toBe(true);
    expect(await settingOn(doc)).toBe(true);
  });

  it('a new document with no default header or footer gets no warning', async () => {
    const { doc } = await start();
    const result = await doc.batch([even('header') as never]);
    expect(result.warnings).toEqual([]);
    expect(await settingOn(doc)).toBe(true);
  });

  it('content inserted into an even-page header switches them on too', async () => {
    const { doc } = await start();
    await run(doc, [{ action: 'insert', type: 'table', target: 'header', pageType: 'even', rows: [['Left', 'Right']] }]);
    expect(await settingOn(doc)).toBe(true);
  });

  it('removing the last even-page one switches them off', async () => {
    const { doc } = await start();
    await run(doc, [even('header'), even('footer')]);
    await run(doc, [even('header', 'remove')]);
    expect(await settingOn(doc)).toBe(true);
    await run(doc, [even('footer', 'remove')]);
    expect(doc.ast.sectPrFlags?.evenAndOddHeaders).toBe(false);
    expect(await settingOn(doc)).toBe(false);
  });

  it('removing what is not there leaves a document that keeps its even pages empty as it was', async () => {
    const { doc } = await start();
    await run(doc, [even('header'), even('header', 'remove')]);
    writeSettings(doc.parser, doc.ast, { evenAndOddHeaders: true });
    await run(doc, [even('header', 'remove')]);
    expect(await settingOn(doc)).toBe(true);
  });

  it('works on a file that has no settings part, which is then made', async () => {
    const zip = new AdmZip(await (await Document.create({ markdown: 'Text.' })).toBuffer());
    zip.deleteFile('word/settings.xml');
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace(/<Relationship [^>]*Target="settings\.xml"\/>/, '')));
    zip.updateFile('[Content_Types].xml', Buffer.from(zip.readAsText('[Content_Types].xml').replace(/<Override PartName="\/word\/settings\.xml"[^>]*\/>/, '')));
    const doc = await Document.open(zip.toBuffer());
    await run(doc, [even('header')]);
    expect(await settingOn(doc)).toBe(true);
  });

  it('a single operation says it too', async () => {
    const { doc } = await start();
    await run(doc, [{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Every page' }]);
    const result = await new OperationEngine(doc.ast, doc.parser).execute(even('header') as never);
    expect(result.warnings.join(' ')).toContain('show on odd pages only');
  });
});

describe('section ids are the same live and after reopening', () => {
  const sections = (doc: Document): string[] => doc.ast.sections.map((s) => s.id);
  const breakAfter = (anchor: string): object => ({ action: 'insert', anchor, position: 'after', type: 'sectionBreak' });

  it('a new section is named by the break that starts it', async () => {
    const { doc, ids } = await start();
    await run(doc, [breakAfter(ids.intro)]);
    expect(sections(doc)[0]).toBe('sec_root');
    expect(sections(doc)[1]).toMatch(/^sec_[0-9A-F]{8}$/);
    expect(sections(doc)).toEqual(sections(await reopen(doc)));
  });

  it('a split gives the same names', async () => {
    const { doc, ids } = await start();
    await run(doc, [{ action: 'section', operation: 'split', target: ids.closing }]);
    expect(sections(doc)).toEqual(sections(await reopen(doc)));
  });

  it('a section keeps its name when a section is added above it', async () => {
    const { doc, ids } = await start();
    await run(doc, [breakAfter(ids.table)]);
    const [, last] = sections(doc);
    await run(doc, [breakAfter(ids.intro)]);
    expect(sections(doc)).toHaveLength(3);
    expect(sections(doc)[2]).toBe(last);
    expect(sections(doc)).toEqual(sections(await reopen(doc)));
  });

  it('the text an agent reads lists them, so that it can name one', async () => {
    const { doc, ids } = await start();
    expect(await doc.inspect()).not.toContain('> sections:');
    await run(doc, [breakAfter(ids.intro)]);
    const [first, second] = sections(doc);
    const line = `> sections: 1=${first} 2=${second}`;
    expect(await doc.inspect()).toContain(line);
    expect(readDocument(doc.parser, doc.ast, { fidelity: 'standard', windowingRequested: false, label: 'inspect', toon: new ToonGenerator() }).toonText).toContain(line);
    expect(readDocument(doc.parser, doc.ast, { fidelity: 'standard', offset: 1, limit: 2, windowingRequested: true, label: 'inspect', toon: new ToonGenerator() }).toonText).toContain(line);
  });

  it('a name whose break is gone is refused', async () => {
    const { doc, ids } = await start();
    await run(doc, [breakAfter(ids.intro)]);
    const [, gone] = sections(doc);
    await run(doc, [{ action: 'section', operation: 'merge', sectionIndex: 1 }]);
    expect(sections(doc)).toEqual(['sec_root']);
    await expect(doc.batch([{ action: 'pageSetup', target: gone, orientation: 'landscape' } as never])).rejects.toThrow('not found');
  });
});
