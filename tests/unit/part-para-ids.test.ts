import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, validateDocxBuffer } from '@attentionform/astra-engine';
import { searchDocument } from '../../packages/engine/src/search';
import { makeDocx } from '../helpers/make-docx';

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const p = (text: string, id?: string): string => `<w:p${id ? ` ${W14} w14:paraId="${id}"` : ''}><w:r><w:t>${text}</w:t></w:r></w:p>`;

const ids = (parser: DocxParser) => Object.fromEntries(parser.getHeaderFooterParagraphIds().map((x) => [x.part, x.ids]));
const partText = (docx: Buffer, name: string) => new AdmZip(docx).readAsText(name);
const attrIds = (xml: string) => [...xml.matchAll(/w14:paraId="([0-9A-F]{8})"/g)].map((m) => m[1]);

describe('header and footer paragraphs have stable ids', () => {
  const parts = { body: p('Body one') + p('Body two'), header: p('Header one') + p('Header two'), footer: p('Footer one') };

  it('gives each paragraph a valid id, unique across the body, header and footer, and the same on every read', async () => {
    const first = new DocxParser(makeDocx(parts));
    await first.getAST();
    const all = Object.values(ids(first)).flat();
    expect(all).toHaveLength(3);
    for (const id of all) expect(id).toMatch(/^[0-9A-F]{8}$/);
    expect(new Set(all).size).toBe(3);
    const second = new DocxParser(makeDocx(parts));
    await second.getAST();
    expect(ids(second)).toEqual(ids(first));
  });

  it('puts the id on the search hit of a header or footer paragraph', async () => {
    const parser = new DocxParser(makeDocx(parts));
    const ast = await parser.getAST();
    const header = (await searchDocument(parser, ast, 'Header two')).matches[0];
    expect(header.kind).toBe('header');
    expect(header.paragraphId).toBe(ids(parser)['word/header1.xml'][1]);
    const footer = (await searchDocument(parser, ast, 'Footer one')).matches[0];
    expect(footer.paragraphId).toBe(ids(parser)['word/footer1.xml'][0]);
    expect((await searchDocument(parser, ast, 'Body one')).matches[0].paragraphId).toBeUndefined();
  });

  it('keeps an id the paragraph carries and nothing else uses', async () => {
    const parser = new DocxParser(makeDocx({ ...parts, header: p('Header one', '1A2B3C4D') + p('Header two') }));
    await parser.getAST();
    expect(ids(parser)['word/header1.xml'][0]).toBe('1A2B3C4D');
  });

  it('gives a new id to a header paragraph that repeats one of the body, and says so', async () => {
    const parser = new DocxParser(makeDocx({ body: p('Body one', '1A2B3C4D'), header: p('Header one', '1A2B3C4D') }));
    await parser.getAST();
    expect(ids(parser)['word/header1.xml'][0]).not.toBe('1A2B3C4D');
    expect(parser.getDuplicateParaIds().map((d) => d.paraId)).toEqual(['1A2B3C4D']);
    expect(parser.renumberDuplicateParaIds()).toHaveLength(1);
    expect(parser.getDuplicateParaIds()).toEqual([]);
    const saved = parser.rezip();
    expect(attrIds(partText(saved, 'word/header1.xml'))).toEqual([ids(parser)['word/header1.xml'][0]]);
  });

  it('writes the id of every paragraph when a part is saved, so a reload gives the same ids', async () => {
    const parser = new DocxParser(makeDocx(parts));
    await parser.getAST();
    const given = ids(parser)['word/header1.xml'];
    const zip = parser.getZipAdapter();
    zip.writeText('word/header1.xml', zip.readText('word/header1.xml').replace('Header two', 'Header 2 edited'));
    const saved = parser.rezip();
    expect(attrIds(partText(saved, 'word/header1.xml'))).toEqual(given);
    expect((await validateDocxBuffer(saved)).ok).toBe(true);
    const reopened = new DocxParser(saved);
    await reopened.getAST();
    expect(ids(reopened)['word/header1.xml']).toEqual(given);
    expect(ids(reopened)['word/footer1.xml']).toEqual(ids(parser)['word/footer1.xml']);
  });

  it('does not rewrite a part that no edit changed', async () => {
    const parser = new DocxParser(makeDocx(parts));
    await parser.getAST();
    const saved = parser.rezip();
    expect(partText(saved, 'word/footer1.xml')).toBe(partText(makeDocx(parts), 'word/footer1.xml'));
  });

  it('keeps the id of a header paragraph when a tracked edit puts a new paragraph before it, and after reject', async () => {
    const parser = new DocxParser(makeDocx(parts));
    const ast = await parser.getAST();
    const given = ids(parser)['word/header1.xml'][0];
    ast.settings.trackChanges = true;
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'New header' }] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const saved = parser.rezip();
    const xml = partText(saved, 'word/header1.xml');
    const oldParagraph = xml.split('</w:p>').find((x) => x.includes('Header one'))!;
    expect(oldParagraph).toContain(`w14:paraId="${given}"`);
    expect(xml.match(/xmlns:w14/g)).toHaveLength(1);
  });

  it('pins the ids of a part before an edit changes its paragraphs', async () => {
    const parser = new DocxParser(makeDocx({ ...parts, header: p('First') + p('Second') }));
    const ast = await parser.getAST();
    const given = ids(parser)['word/header1.xml'];
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType: 'header', xmlContent: '<w:p><w:r><w:t>Zero</w:t></w:r></w:p>' }] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(attrIds(partText(parser.rezip(), 'word/header1.xml'))).toHaveLength(parser.getHeaderFooterParagraphIds().find((x) => x.part === 'word/header1.xml')!.ids.length);
    expect(given).toHaveLength(2);
  });
});
