import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, applyDocumentIdentity, deriveTitleFromContent, isPlaceholderTitle, DERIVED_TITLE_MAX } from '../src/internal';
import { composeDocument } from '../src/compose/markdown';
import { refreshTitleFields } from '../src/manipulators/core-properties';

const coreXml = (parser: DocxParser) => new AdmZip(parser.rezip()).readAsText('docProps/core.xml');
const dcTitle = (parser: DocxParser) => /<dc:title>([^<]*)<\/dc:title>/.exec(coreXml(parser))?.[1];
const dcCreator = (parser: DocxParser) => /<dc:creator>([^<]*)<\/dc:creator>/.exec(coreXml(parser))?.[1];

describe('placeholder titles', () => {
  it('knows the template names and empty text', () => {
    for (const t of ['Report', 'Memo', 'Letter', 'Api Spec', 'Bar Chart 3d', '', '  ', undefined]) {
      expect(isPlaceholderTitle(t), String(t)).toBe(true);
    }
    expect(isPlaceholderTitle('MCP Engine Evaluation 2026')).toBe(false);
    expect(isPlaceholderTitle('My Report')).toBe(false);
  });
});

describe('the title is written from the content when it is still a placeholder', () => {
  it('compose: dc:title becomes the first Heading 1 and the result says where it came from', async () => {
    const parser = DocxParser.createNewDocument('blank');
    expect(dcTitle(parser)).toBe('');
    const result = await composeDocument(parser, '# MCP Engine Evaluation 2026\n\nBody text.\n');
    expect(result.success).toBe(true);
    expect(result.titleSetFrom).toBe('Heading 1');
    expect(dcTitle(parser)).toBe('MCP Engine Evaluation 2026');
  });

  it.each(['memo', 'letter'])('%s: the text put in the title place becomes dc:title when the file is saved', async (name) => {
    const parser = DocxParser.createNewDocument(name as never);
    expect(dcTitle(parser)).toBe('');
    const ast = await parser.getAST();
    const filled = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'fill', values: { title: 'Q4 Hiring Plan' } }] as never });
    expect(filled.success, JSON.stringify(filled.errors)).toBe(true);
    const identity = applyDocumentIdentity(await parser.getAST(), parser);
    expect(identity).toMatchObject({ title: 'Q4 Hiring Plan', titleSetFrom: 'title place' });
    expect(dcTitle(parser)).toBe('Q4 Hiring Plan');
  });

  it('a title place that still holds its prompt gives no title', async () => {
    for (const name of ['memo', 'letter']) {
      const parser = DocxParser.createNewDocument(name as never);
      expect(deriveTitleFromContent(await parser.getAST())).toBeNull();
    }
  });

  it('a title the file already had is never changed', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'metadata', operation: 'setProperties', title: 'Chosen Title' }] as never });
    const result = await composeDocument(parser, '# Something Else\n');
    expect(result.titleSetFrom).toBeUndefined();
    expect(dcTitle(parser)).toBe('Chosen Title');
  });

  it('an explicit metadata title later in the same batch as a cover page wins', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    const out = await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'coverPage', title: 'Cover Title' },
        { action: 'metadata', operation: 'setProperties', title: 'Explicit Title' },
      ] as never,
    });
    expect(out.success, JSON.stringify(out.errors)).toBe(true);
    expect(dcTitle(parser)).toBe('Explicit Title');
  });

  it('a cover page sets the title from the cover', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'coverPage', title: 'Annual Report 2026' }] as never });
    expect(dcTitle(parser)).toBe('Annual Report 2026');
  });

  it('the Title of a cover band (a table) gives the title, and an unfilled prompt in brackets does not', async () => {
    const parser = DocxParser.createNewDocument('report');
    const ast = await parser.getAST();
    // The report's cover holds "[Report title]" in a table: not a title, so the first Heading 1 is the proposal.
    expect(deriveTitleFromContent(ast)).toMatchObject({ from: 'Heading 1' });
    const band = ast.sections.flatMap((x) => x.nodes).find((n) => n.type === 'table')!;
    const title = Array.from(band.xml.getElementsByTagName('w:p')).find((p) => /\[Report title\]/.test(p.textContent ?? ''))!;
    for (const t of Array.from(title.getElementsByTagName('w:t'))) t.textContent = 'Q3 Review';
    expect(deriveTitleFromContent(ast)).toEqual({ title: 'Q3 Review', from: 'title place' });
  });

  it('the title field in the header of a template shows the new title, not the one it was written with', async () => {
    const parser = DocxParser.createNewDocument('technical-spec');
    const ast = await parser.getAST();
    const header = (): string => new AdmZip(parser.rezip()).readAsText('word/header1.xml');
    expect(header()).toMatch(/STYLEREF "Document Title"[\s\S]*separate/);
    const title = ast.sections.flatMap((x) => x.nodes).find((n) => n.type === 'paragraph' && /\[Service name\]/.test(n.xml.textContent ?? ''))!;
    for (const t of Array.from(title.xml.getElementsByTagName('w:t'))) t.textContent = 'Payments & Refunds <API>';
    applyDocumentIdentity(ast, parser);
    expect(dcTitle(parser)).toBe('Payments &amp; Refunds &lt;API&gt;');
    expect(header()).toContain('<w:t xml:space="preserve">Payments &amp; Refunds &lt;API&gt;</w:t>');
  });

  it.each([
    ['runs with the revision ids of Word', '<w:r w:rsidR="00A70E3F"><w:fldChar w:fldCharType="begin"/></w:r><w:r w:rsidR="00A70E3F"><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r w:rsidR="00A70E3F"><w:fldChar w:fldCharType="separate"/></w:r><w:r w:rsidR="00A70E3F"><w:rPr><w:noProof/></w:rPr><w:t>Old</w:t></w:r><w:r w:rsidR="00A70E3F"><w:fldChar w:fldCharType="end"/></w:r>'],
    ['a field with no separator', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
    ['a separator and no shown text', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
    ['an empty shown run that closes itself', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
    ['shown text split in two runs', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Old </w:t></w:r><w:r><w:t>title</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'],
  ])('a TITLE field of %s shows the new title', (_name, field) => {
    const parts = new Map([['word/header2.xml', `<w:hdr><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>${field}</w:p></w:hdr>`]]);
    refreshTitleFields({ entryNames: () => [...parts.keys()], readText: (n: string) => parts.get(n)!, writeText: (n: string, t: string) => void parts.set(n, t) } as never, 'New & Better');
    const out = parts.get('word/header2.xml')!;
    expect(out).toContain('<w:t xml:space="preserve">New &amp; Better</w:t>');
    expect(out).not.toMatch(/Old/);
    expect(out.match(/fldCharType="separate"/g)).toHaveLength(1);
    expect(out.indexOf('separate')).toBeLessThan(out.indexOf('New &amp;'));
    expect(out.indexOf('New &amp;')).toBeLessThan(out.indexOf('fldCharType="end"'));
  });

  it('a blank document has no content to take a title from, so its title stays empty', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    expect(deriveTitleFromContent(ast)).toBeNull();
    expect(applyDocumentIdentity(ast, parser).titleSetFrom).toBeUndefined();
  });

  it('a body built with plain inserts gets its title at save time (applyDocumentIdentity)', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    const first = ast.sections[0].nodes[0].id;
    await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'insert', type: 'paragraph', id: 'h_review', anchor: first, position: 'after', text: 'Quarterly Review' },
        { action: 'namedStyle', operation: 'apply', target: 'h_review', styleName: 'Heading1' },
      ] as never,
      sequential: true,
    });
    const result = applyDocumentIdentity(ast, parser);
    expect(result.titleSetFrom).toBe('Heading 1');
    expect(dcTitle(parser)).toBe('Quarterly Review');
  });

  it('cuts a very long heading to the limit and collapses white space', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const long = 'Word '.repeat(100);
    await composeDocument(parser, `# ${long}\n`);
    const title = dcTitle(parser)!;
    expect(title.length).toBeLessThanOrEqual(DERIVED_TITLE_MAX);
    expect(title.startsWith('Word Word')).toBe(true);
    expect(title).not.toMatch(/\s{2,}/);
  });
});

describe('the creator follows a configured author, and only replaces the tool default', () => {
  it('fills the empty creator of a new file with the session author, and lastModifiedBy follows', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    ast.settings.defaultAuthor = 'Ada Lovelace';
    const result = applyDocumentIdentity(ast, parser);
    expect(result.creatorSet).toBe('Ada Lovelace');
    expect(dcCreator(parser)).toBe('Ada Lovelace');
    expect(coreXml(parser)).toContain('<cp:lastModifiedBy>Ada Lovelace</cp:lastModifiedBy>');
  });

  it('a new file has no creator when no author is configured (never "ASTra")', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    expect(applyDocumentIdentity(ast, parser).creatorSet).toBeUndefined();
    expect(dcCreator(parser)).toBe('');
  });

  it('never replaces a creator the file already had', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'metadata', operation: 'setProperties', creator: 'Grace Hopper' }] as never });
    ast.settings.defaultAuthor = 'Ada Lovelace';
    expect(applyDocumentIdentity(ast, parser).creatorSet).toBeUndefined();
    expect(dcCreator(parser)).toBe('Grace Hopper');
  });
});

describe('a title the file already has is kept unless ASTra wrote it as a placeholder', () => {
  /** A new template document re-labelled as written by another application, with the given dc:title. */
  async function importedWith(application: string, title: string) {
    const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
    zip.updateFile('docProps/app.xml', Buffer.from(zip.readAsText('docProps/app.xml').replace(/<Application>[^<]*<\/Application>/, `<Application>${application}</Application>`)));
    zip.updateFile('docProps/core.xml', Buffer.from(zip.readAsText('docProps/core.xml').replace(/<dc:title>[^<]*<\/dc:title>|<dc:title\/>/, `<dc:title>${title}</dc:title>`)));
    const parser = new DocxParser(zip.toBuffer());
    const ast = await parser.getAST();
    const first = ast.sections[0].nodes[0].id;
    await new OperationEngine(ast, parser).executeBatch({
      operations: [
        { action: 'insert', type: 'paragraph', id: 'h1', anchor: first, position: 'after', text: 'Quarterly Review' },
        { action: 'namedStyle', operation: 'apply', target: 'h1', styleName: 'Heading1' },
      ] as never,
      sequential: true,
    });
    return { parser, ast };
  }

  for (const title of ['Report', 'Memo', 'Blank Document']) {
    it(`an imported document titled "${title}" keeps it on save`, async () => {
      const { parser, ast } = await importedWith('Microsoft Office Word', title);
      const result = applyDocumentIdentity(ast, parser);
      expect(result.titleSetFrom).toBeUndefined();
      expect(dcTitle(parser)).toBe(title);
    });
  }

  it('a document ASTra created from a template still gets its placeholder replaced', async () => {
    const { parser, ast } = await importedWith('ASTra', 'Report');
    expect(applyDocumentIdentity(ast, parser).titleSetFrom).toBe('Heading 1');
    expect(dcTitle(parser)).toBe('Quarterly Review');
  });

  it('an imported document with no title stays without one', async () => {
    const { parser, ast } = await importedWith('Microsoft Office Word', '');
    expect(applyDocumentIdentity(ast, parser).titleSetFrom).toBeUndefined();
    expect(dcTitle(parser) ?? '').toBe('');
  });

  it('an edit of another application\'s file leaves its title and its application name, also after a second save', async () => {
    const { parser, ast } = await importedWith('Microsoft Office Word', '');
    let current = parser;
    let tree = ast;
    for (const text of ['Summary of changes', 'More']) {
      await new OperationEngine(tree, current).executeBatch({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', text }] as never });
      applyDocumentIdentity(tree, current);
      current = new DocxParser(current.rezip(tree));
      tree = await current.getAST();
    }
    expect(dcTitle(current) ?? '').toBe('');
    expect(current.getZipAdapter().readText('docProps/app.xml')).toContain('Microsoft Office Word');
  });
});
