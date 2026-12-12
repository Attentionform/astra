/**
 * The sample body of a template (UX-3). Untouched, compose replaces it. Edited by a person, compose appends and says how to replace it; only
 * `body: "replace"` removes a person's edit. The result always says which happened.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument, OperationEngine } from '../../packages/engine/src/internal';

const documentXml = (p: DocxParser): string => p.readDocumentXml();

async function editedReport(): Promise<DocxParser> {
  const parser = DocxParser.createNewDocument('report');
  const ast = await parser.getAST();
  const node = ast.sections.flatMap((s) => s.nodes).find((n) => String(n.metadata.text ?? '').includes('Summarise the purpose'))!;
  const done = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'replace', target: node.id, text: 'MY OWN WORDS' }] });
  expect(done.success).toBe(true);
  return parser;
}

async function refusedWithoutWriting(parser: DocxParser, pattern: RegExp, options: object): Promise<void> {
  const before = parser.rezip({ reproducible: true });
  await expect(composeDocument(parser, 'Body.\n', options)).rejects.toThrow(pattern);
  expect(parser.rezip({ reproducible: true }).equals(before)).toBe(true);
}

describe('compose and the sample body of a template', () => {
  it('replaces an untouched sample body and says so', async () => {
    const result = await composeDocument(DocxParser.createNewDocument('report'), '# Plan\n\nBody.\n');
    expect(result.success).toBe(true);
    expect(result.sampleBody).toBe('replaced');
  });

  it('appends after an edited sample body, keeps the edit and says how to replace it', async () => {
    const parser = await editedReport();
    const result = await composeDocument(parser, '# Plan\n\nBody.\n');
    expect(result.success).toBe(true);
    expect(result.sampleBody).toBe('appended');
    expect(documentXml(parser)).toContain('MY OWN WORDS');
    const note = result.warnings.find((w) => w.startsWith('TEMPLATE_REGION_EDITED'));
    expect(note).toMatch(/you edited the sample body/i);
    expect(note).toContain('--replace-body');
    expect(note).toContain('body: "replace"');
  });

  it('body "replace" removes the edited sample body, keeps the furniture and says so', async () => {
    const parser = await editedReport();
    const result = await composeDocument(parser, '# Plan\n\nBody.\n', { body: 'replace' });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(result.sampleBody).toBe('replaced');
    const xml = documentXml(parser);
    expect(xml).not.toContain('MY OWN WORDS');
    expect(xml).toContain('Contents');
    expect(xml).toContain('Body.');
    expect(result.warnings.filter((w) => w.startsWith('TEMPLATE_'))).toEqual([]);
    expect((await parser.validateOOXML()).ok).toBe(true);
  });

  it('a second compose with body "replace" is refused: there is no sample body any more', async () => {
    const parser = DocxParser.createNewDocument('report');
    expect((await composeDocument(parser, 'First.\n')).success).toBe(true);
    await refusedWithoutWriting(parser, /nothing to replace.*already/is, { body: 'replace' });
  });

  it('body "replace" is refused on a document that has no sample body, and together with an anchor', async () => {
    const ordinary = DocxParser.createNewDocument('blank');
    expect((await composeDocument(ordinary, 'Words.\n')).success).toBe(true);
    await refusedWithoutWriting(ordinary, /no sample body/i, { body: 'replace' });
    await refusedWithoutWriting(DocxParser.createNewDocument('report'), /anchor.*body|body.*anchor/is, { body: 'replace', anchor: 'end' });
    await refusedWithoutWriting(DocxParser.createNewDocument('report'), /body must be "replace"/i, { body: 'all' });
  });

  it('a new blank document has nothing to keep: body "replace" composes as usual', async () => {
    const result = await composeDocument(DocxParser.createNewDocument('blank'), 'Words.\n', { body: 'replace' });
    expect(result.success).toBe(true);
  });

  it('an ordinary compose reports no sample body', async () => {
    const result = await composeDocument(DocxParser.createNewDocument('blank'), 'Words.\n');
    expect(result.sampleBody).toBeUndefined();
  });
});
