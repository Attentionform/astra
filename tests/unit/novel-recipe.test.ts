/**
 * The novel is a recipe like the other templates: the manuscript look is set with `namedStyle modify` on the styles of a blank document, so the printed
 * recipe gives the same document on any blank page, and the places are named.
 */
import { describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, composeDocument } from '../../packages/engine/src';
import { listPlaceholders } from '../../packages/engine/src/placeholders';
import { recipeOf } from '../../packages/engine/src/templates/catalog';
import { inEveryLayer } from '../helpers/layers';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';

const part = (p: DocxParser, name: string): string => p.getZipAdapter().readTextOrNull(name) ?? '';
const style = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}"[^]*?</w:style>`).exec(xml)?.[0] ?? '';
const names = async (p: DocxParser): Promise<string[]> => listPlaceholders(p, await p.getAST()).map((h) => h.slot ?? h.text);

describe('the novel recipe', () => {
  it('gives the manuscript look through styles that the recipe sets', () => {
    const xml = part(DocxParser.createNewDocument('novel'), 'word/styles.xml');
    expect(style(xml, 'BodyText')).toMatch(/w:line="480"[^>]*\/>.*w:firstLine="720"/s);
    expect(style(xml, 'Heading1')).toMatch(/<w:pageBreakBefore\/>/);
    expect(style(xml, 'Heading1')).toMatch(/w:jc w:val="center"/);
    expect(style(xml, 'Title')).toMatch(/<w:caps\/>/);
    expect(style(xml, 'Title')).toMatch(/w:ascii="Times New Roman"/);
    expect(style(xml, 'Normal')).toMatch(/w:sz w:val="24"/);
    // A running header there is plain text: no rule.
    expect(style(xml, 'HeaderRule')).toMatch(/w:bottom w:val="nil"/);
  });

  it('also sets the styles a writer reaches for later: a quote, a callout, a caption and code are plain, in the colour of the text, with no rule, tint or box', () => {
    const xml = part(DocxParser.createNewDocument('novel'), 'word/styles.xml');
    for (const id of ['Quote', 'Callout', 'Code']) {
      expect(style(xml, id), `${id} has no border`).not.toMatch(/<w:pBdr>(?:(?!<\/w:pBdr>).)*w:val="single"/s);
      expect(style(xml, id), `${id} has no tint`).not.toMatch(/<w:shd /);
    }
    // The design's blue accent and grey are not in any of them: the colour is the ink of the manuscript (111111).
    for (const id of ['Quote', 'Callout', 'Caption', 'Code']) expect(style(xml, id), `${id} colour`).not.toMatch(/w:color w:val="(?!111111)[0-9A-Fa-f]{6}"/);
    // A quote is indented and double spaced like the text; code is in a typewriter face.
    expect(style(xml, 'Quote')).toMatch(/w:line="480"/);
    expect(style(xml, 'Quote')).toMatch(/w:left="720"/);
    expect(style(xml, 'Code')).toMatch(/w:ascii="Courier New"/);
    // A list does not take the first-line indent of the text.
    for (const id of ['ListBullet', 'ListNumber']) expect(style(xml, id), id).toMatch(/w:firstLine="0"/);
  });

  it('is the same document as the printed recipe on a blank page', async () => {
    const made = DocxParser.createNewDocument('novel');
    const blank = DocxParser.createNewDocument('blank');
    const result = new OperationEngine(blank.readAST(), blank).executeBatchSync({ operations: recipeOf('novel').operations });
    expect(result.success, JSON.stringify(result)).toBe(true);
    const flat = (p: DocxParser): string => part(new DocxParser(p.rezip()), 'word/styles.xml').replace(/\s+/g, ' ');
    expect(flat(blank)).toBe(flat(made));
  });

  it('names every place and puts the running header on the pages after the title page', async () => {
    const made = DocxParser.createNewDocument('novel');
    expect(await names(made)).toEqual(['author_name', 'street_address', 'city', 'email_phone', 'title', 'byline_name', 'word_count', 'opening_line', 'chapter_text', 'surname']);
    const header = part(made, 'word/header2.xml') + part(made, 'word/header1.xml');
    expect(header).toContain('astra_slot_surname');
    expect(header).toMatch(/ STYLEREF "Document Title" /);
    expect(header).toMatch(/PAGE/);
    expect(part(made, 'word/document.xml')).toMatch(/<w:titlePg\/>/);
  });

  it('takes the fonts of a style guide in place of Times New Roman', () => {
    const { config } = parseStyleGuide('# Style Guide: Probe\n\n## Typography\n- Font Family: Georgia\n');
    const xml = part(DocxParser.createNewDocument('novel', { guide: config }), 'word/styles.xml');
    expect(style(xml, 'BodyText') + style(xml, 'Normal')).toMatch(/Georgia/);
    expect(style(xml, 'Title')).toMatch(/w:ascii="Georgia"/);
    expect(style(xml, 'Normal')).not.toMatch(/Times New Roman/);
  });

  it('fills the surname of the running header and the title of the file, and composes a chapter in place of the sample', async () => {
    const parser = DocxParser.createNewDocument('novel');
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [{ action: 'fill', values: { surname: 'Okafor', title: 'The Long Road' } }] as never });
    expect(result.success, JSON.stringify(result)).toBe(true);
    const text = parser.getZipAdapter().readText('word/header2.xml') + parser.getZipAdapter().readText('word/header1.xml');
    expect(text).toContain('Okafor');
    const composed = await composeDocument(parser, '# Chapter One\n\nIt began in rain.\n\nThe road was long.\n', { anchor: 'end' } as never).catch((e: Error) => e.message);
    expect(typeof composed === 'string' ? composed : 'ok').toBe('ok');
  });

  it('a header place is the same in the CLI, MCP, toolkit and Document', async () => {
    const operations = [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Surname / {title} / {page}', alignment: 'right', placeholder: { name: 'surname' }, match: 'Surname' }];
    const header = await inEveryLayer(operations, 'word/header1.xml');
    for (const layer of Object.values(header)) expect(layer).toContain('astra_slot_surname');
    const [first, ...rest] = Object.values(header);
    for (const layer of rest) expect(layer).toBe(first);
  });

  it('refuses match without placeholder, and words that the text does not have', async () => {
    const run = async (extra: Record<string, unknown>): Promise<string> => {
      const parser = DocxParser.createNewDocument('blank');
      const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Hello', ...extra }] as never });
      return result.success ? 'ok' : String(result.errors[0]?.error);
    };
    expect(await run({ match: 'Hello' })).toMatch(/match belongs to a placeholder/);
    expect(await run({ placeholder: true, match: 'nope' })).toMatch(/no words "nope"/);
    expect(await run({ placeholder: true, match: 'Hello' })).toBe('ok');
  });

  it('front matter author fills the contact name, the byline and the running header does not need it', async () => {
    const parser = DocxParser.createNewDocument('novel');
    await composeDocument(parser, '---\ntitle: The Long Road\nauthor: Ada Okafor\n---\n\n# Chapter One\n\nIt began in rain.\n', {} as never);
    const left = await names(parser);
    expect(left).not.toContain('author_name');
    expect(left).not.toContain('byline_name');
    expect(left).not.toContain('title');
    expect(left).toContain('surname');
  });
});
