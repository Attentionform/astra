/**
 * `coverPage` draws the cover of the report or the proposal template before the first paragraph of any document, with the operations the template
 * draws its own cover with. These tests hold the result to the template: the same places, the same look, in a section of its own that reaches the
 * edge of the paper while the rest of the document keeps its page.
 */
import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, validateDocxBuffer } from '../../packages/engine/src';
import { listPlaceholders } from '../../packages/engine/src/placeholders';
import { validateOperationStrict } from '../../packages/engine/src/operation-schema';
import { makeDocx } from '../helpers/make-docx';
import { inEveryLayer } from '../helpers/layers';

const COVER = { action: 'coverPage', title: 'Harbour Redevelopment', subtitle: 'A plan for the east quay', client: 'Northwind Ltd', author: 'Ada Okafor', date: '12 December 2026' };

async function withBody(): Promise<{ parser: DocxParser; engine: OperationEngine; ast: Awaited<ReturnType<DocxParser['getAST']>> }> {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, '# Scope\n\nThe works cover the east quay.\n\n## Timing\n\nSix months.\n', { anchor: 'end' } as never);
  const ast = await parser.getAST();
  return { parser, ast, engine: new OperationEngine(ast, parser) };
}
const xmlOf = (p: DocxParser): string => new AdmZip(p.rezip()).readAsText('word/document.xml');
const texts = (xml: string): string[] => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]);

describe('coverPage', () => {
  for (const design of ['report', 'proposal'] as const) {
    it(`puts the ${design} cover before the first paragraph, keeps the body after it, and the file is valid`, async () => {
      const { parser, ast, engine } = await withBody();
      const result = await engine.executeBatch({ operations: [{ ...COVER, template: design }] } as never);
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      expect(result.appliedCount).toBe(1);
      const all = texts(xmlOf(parser));
      for (const given of ['Harbour Redevelopment', 'A plan for the east quay', 'Northwind Ltd', 'Ada Okafor', '12 December 2026']) expect(all, given).toContain(given);
      // The cover comes first and the body after it, in a section of its own.
      expect(all.indexOf('Harbour Redevelopment')).toBeLessThan(all.indexOf('Scope'));
      expect(ast.sections.length).toBeGreaterThanOrEqual(2);
      expect((await validateDocxBuffer(parser.rezip(ast))).ok).toBe(true);
    });
  }

  it('goes before a document whose first section has a header and a footer: the cover drops them, the body keeps them', async () => {
    const { parser, engine } = await withBody();
    for (const targetType of ['header', 'footer'] as const) {
      const set = await engine.executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType, sectionIndex: 1, text: `RUNNING ${targetType}` }] } as never);
      expect(set.success, JSON.stringify(set.errors)).toBe(true);
    }
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [COVER] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const zip = new AdmZip(parser.rezip());
    const parts = zip.getEntries().map((e) => e.entryName).filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n));
    const withWords = (kind: string): number => parts.filter((n) => n.includes(kind) && zip.readAsText(n).includes(`RUNNING ${kind}`)).length;
    expect(withWords('header')).toBe(1);
    expect(withWords('footer')).toBe(1);
    // The first section (the cover) points at the empty ones, the body section at the ones with words.
    const sections = [...xmlOf(parser).matchAll(/<w:sectPr[^>]*>[^]*?<\/w:sectPr>/g)].map((m) => m[0]);
    expect(sections).toHaveLength(2);
    const target = (sectPr: string, kind: string): string => {
      const id = new RegExp(`<w:${kind}Reference [^>]*w:type="default"[^>]*r:id="([^"]+)"|<w:${kind}Reference [^>]*r:id="([^"]+)"[^>]*w:type="default"`).exec(sectPr);
      const rid = id ? id[1] ?? id[2] : '';
      return /Id="rid"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="rid"/.exec(zip.readAsText('word/_rels/document.xml.rels').replace(new RegExp(`Id="${rid}"`, 'g'), 'Id="rid"'))?.slice(1).find(Boolean) ?? '';
    };
    for (const kind of ['header', 'footer']) {
      expect(zip.readAsText(`word/${target(sections[0], kind)}`), `cover ${kind}`).not.toContain(`RUNNING ${kind}`);
      expect(zip.readAsText(`word/${target(sections[1], kind)}`), `body ${kind}`).toContain(`RUNNING ${kind}`);
    }
    expect((await validateDocxBuffer(parser.rezip())).ok).toBe(true);
  });

  it('refuses, and changes nothing, when the first section\'s header has a picture or a link that a copy for the body would lose', async () => {
    const { parser, engine } = await withBody();
    expect((await engine.executeBatch({ operations: [{ action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 1, text: 'RUNNING header' }] } as never)).success).toBe(true);
    const part = parser.getZipAdapter().entryNames!().find((n: string) => /^word\/header\d*\.xml$/.test(n))!;
    parser.getZipAdapter().writeText(part.replace('word/', 'word/_rels/') + '.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    const before = parser.readDocumentXml();
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: [COVER] } as never);
    expect(result.success).toBe(false);
    expect(JSON.stringify(result.errors)).toContain('picture or a link');
    expect(parser.readDocumentXml().replace(/ w14:(paraId|textId)="[^"]*"/g, '')).toBe(before.replace(/ w14:(paraId|textId)="[^"]*"/g, ''));
  });

  it('gives the cover section no margins and leaves the page of the rest of the document as it was', async () => {
    const { parser } = await withBody();
    const before = /<w:pgSz [^>]*>[^]*?<w:pgMar [^>]*>/.exec(xmlOf(parser))![0];
    const { engine } = { engine: new OperationEngine(await parser.getAST(), parser) };
    const result = await engine.executeBatch({ operations: [COVER] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const sections = [...xmlOf(parser).matchAll(/<w:sectPr[^>]*>[^]*?<\/w:sectPr>/g)].map((m) => m[0]);
    expect(sections.length).toBe(2);
    expect(sections[0]).toMatch(/<w:pgMar [^>]*w:left="0"[^>]*w:right="0"|<w:pgMar [^>]*w:right="0"[^>]*w:left="0"/);
    expect(sections[1]).toContain(/<w:pgSz [^>]*>/.exec(before)![0]);
    expect(/<w:pgMar [^>]*>/.exec(sections[1])![0]).toBe(/<w:pgMar [^>]*>/.exec(before)![0]);
  });

  it('leaves the places that were not given as places to fill, and fill takes them', async () => {
    const { parser, ast, engine } = await withBody();
    expect((await engine.executeBatch({ operations: [{ action: 'coverPage', title: 'Only a title' }] } as never)).success).toBe(true);
    const places = listPlaceholders(parser, ast).map((hit) => hit.slot);
    expect(places).toEqual(expect.arrayContaining(['subtitle', 'client', 'author', 'date']));
    expect(places).not.toContain('title');
    const filled = await engine.executeBatch({ operations: [{ action: 'fill', values: { client: 'Northwind Ltd', date: '1 March 2027' } }] } as never);
    expect(filled.success, JSON.stringify(filled.errors)).toBe(true);
    expect(texts(xmlOf(parser))).toEqual(expect.arrayContaining(['Northwind Ltd', '1 March 2027']));
  });

  it('takes its fields from params as well, and the nested value wins', async () => {
    const { parser, engine } = await withBody();
    const result = await engine.executeBatch({ operations: [{ action: 'coverPage', title: 'Flat', params: { title: 'Nested', template: 'proposal' } }] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const all = texts(xmlOf(parser));
    expect(all).toContain('Nested');
    expect(all).not.toContain('Flat');
  });

  it('works on a file from another program that has none of the cover styles: they are added from the design, and the file stays valid', async () => {
    const parser = new DocxParser(makeDocx({
      styles: '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
      body: '<w:p><w:r><w:t>Body text.</w:t></w:r></w:p>',
    }));
    const ast = await parser.getAST();
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [COVER] } as never);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const styles = new AdmZip(parser.rezip(ast)).readAsText('word/styles.xml');
    for (const id of ['Title', 'Subtitle', 'CoverLabel', 'CoverValue']) expect(styles, id).toContain(`w:styleId="${id}"`);
    // The style the document already had is the document's own.
    expect(styles.match(/w:styleId="Normal"/g)).toHaveLength(1);
    expect((await validateDocxBuffer(parser.rezip(ast))).ok).toBe(true);
  });

  describe('refuses, and changes nothing', () => {
    const refused = async (operation: Record<string, unknown>, fromTemplate?: string): Promise<string> => {
      const parser = fromTemplate ? DocxParser.createNewDocument(fromTemplate) : (await withBody()).parser;
      const ast = await parser.getAST();
      const before = xmlOf(parser);
      const result = await new OperationEngine(ast, parser).executeBatch({ operations: [operation] } as never);
      expect(result.success).toBe(false);
      expect(xmlOf(parser)).toBe(before);
      return JSON.stringify(result.errors);
    };

    it('a document that already has the places of the cover: made from the report or the proposal template', async () => {
      expect(await refused(COVER, 'report')).toMatch(/already has places called/);
      expect(await refused({ ...COVER, template: 'proposal' }, 'proposal')).toMatch(/fill operation/);
    });

    it('a second cover on a document that has one, whose places are filled: a place keeps its name when it is filled', async () => {
      const { parser, engine } = await withBody();
      expect((await engine.executeBatch({ operations: [COVER] } as never)).success).toBe(true);
      // A refused batch puts the file back as it was; the ids that a file gets when it is read again are not a change.
      const plain = (): string => xmlOf(parser).replace(/ w14:(?:paraId|textId)="[0-9A-F]+"/g, '');
      const before = plain();
      const again = await engine.executeBatch({ operations: [{ ...COVER, title: 'Another' }] } as never);
      expect(again.success).toBe(false);
      expect(JSON.stringify(again.errors)).toMatch(/already has places called/);
      expect(plain()).toBe(before);
    });

    it('a design that is not a template cover, a title that is empty, and the names of the old designs', async () => {
      expect(await refused({ ...COVER, template: 'executive' })).toMatch(/schema|template|executive/i);
      expect(await refused({ ...COVER, title: '   ' })).toMatch(/title/);
    });

    it('a title that is not text', async () => {
      expect(await refused({ ...COVER, title: 42 })).toMatch(/title/);
    });
  });

  it('refuses the keys of the old cover, which sized it by hand, when the operation is checked', () => {
    expect(() => validateOperationStrict({ ...COVER, organization: 'Northwind' } as never)).toThrow(/organization/);
    expect(() => validateOperationStrict({ ...COVER, topSpacingBefore: 100 } as never)).toThrow(/topSpacingBefore/);
    expect(() => validateOperationStrict({ ...COVER, template: 'executive' } as never)).toThrow();
  });

  it('does not report the text colour that the dark band took: that is the design', async () => {
    const { engine } = await withBody();
    const result = await engine.executeBatch({ operations: [COVER] } as never);
    expect(result.warnings).toEqual([]);
  });

  describe('composing after a cover on a new blank document', () => {
    const lastSectionTexts = (ast: Awaited<ReturnType<DocxParser['getAST']>>): string[] => ast.sections[ast.sections.length - 1].nodes.map((n) => (n.xml as Element).textContent ?? '');

    it('starts the body on the first line of page 2: the empty paragraph that a new document holds is replaced, as it is without a cover', async () => {
      const parser = DocxParser.createNewDocument('blank');
      const ast = await parser.getAST();
      expect((await new OperationEngine(ast, parser).executeBatch({ operations: [COVER] } as never)).success).toBe(true);
      await composeDocument(parser, '# Scope\n\nThe works cover the east quay.\n');
      const live = await parser.getAST();
      expect(lastSectionTexts(live)).toEqual(['Scope', 'The works cover the east quay.']);
      expect((await validateDocxBuffer(parser.rezip(live))).ok).toBe(true);
    });

    it('keeps an empty paragraph that is not the seed of a new document: one that holds a bookmark, and one in a section that has other content', async () => {
      const parser = DocxParser.createNewDocument('blank');
      const ast = await parser.getAST();
      const result = await new OperationEngine(ast, parser).executeBatch({ operations: [
        COVER,
        { action: 'bookmark', operation: 'insert', target: ast.sections[ast.sections.length - 1].nodes[0].id, name: 'keep_me' },
      ] } as never);
      expect(result.success, JSON.stringify(result.errors)).toBe(true);
      await composeDocument(parser, 'Text after.\n');
      expect(lastSectionTexts(await parser.getAST())).toEqual(['', 'Text after.']);
    });
  });

  it('is one result with one applied operation however many steps draw it, and rolls back with the rest of the batch', async () => {
    const { parser, ast, engine } = await withBody();
    const before = xmlOf(parser);
    const result = await engine.executeBatch({ operations: [COVER, { action: 'insert', type: 'paragraph', anchor: 'no_such_node', position: 'after', text: 'x' }] } as never);
    expect(result.success).toBe(false);
    expect(xmlOf(parser)).toBe(before);
    expect(ast.sections.length).toBe(1);
  });

  it('is the same document through the CLI, the MCP server, the toolkit and Document', async () => {
    const out = await inEveryLayer([COVER, { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'After the cover.' }]);
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
    expect(out.cli).toContain('Harbour Redevelopment');
  }, 120_000);
});
