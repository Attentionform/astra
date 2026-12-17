/**
 * Changing part of a placeholder leaves it a placeholder; replacing all of its words fills it.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

const run = (text: string, prompt = false) =>
  `<w:r>${prompt ? '<w:rPr><w:rStyle w:val="Placeholder"/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;

async function open(body: string) {
  const seed = DocxParser.createNewDocument('blank');
  const zip = new AdmZip(seed.rezip());
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(?=<w:sectPr)/, `<w:body><w:p>${body}</w:p>`)));
  const parser = new DocxParser(zip.toBuffer());
  const ast = await parser.getAST();
  return { parser, ast, id: ast.sections[0].nodes[0].id };
}

/** The runs of the first paragraph as [text, is it still marked as a prompt], deleted runs left out. */
async function runs(parser: DocxParser): Promise<[string, boolean][]> {
  const bytes = parser.rezip();
  expect((await validateBuffer(bytes)).errors).toEqual([]);
  const body = new AdmZip(bytes).readAsText('word/document.xml');
  return [...body.matchAll(/<w:r>([\s\S]*?)<\/w:r>/g)]
    .map((m): [string, boolean] => [/<w:t[^>]*>([^<]*)<\/w:t>/.exec(m[1])?.[1] ?? '', m[1].includes('w:val="Placeholder"')])
    .filter(([text]) => text !== '');
}

async function apply(body: string, operation: Record<string, unknown>) {
  const doc = await open(body);
  const result = await new OperationEngine(doc.ast, doc.parser).executeBatch({ operations: [{ action: 'replace', target: doc.id, ...operation }] as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  return runs(doc.parser);
}

const PROMPT = run('Describe the client goals here.', true);
const SPLIT = run('Describe the client ', true) + run('goals here.', true);

describe.each([['one run', PROMPT], ['two runs', SPLIT]])('a placeholder in %s', (_label, body) => {
  it.each([{}, { trackChanges: true }])('stays a prompt when one word is replaced (%j)', async (extra) => {
    for (const operation of [{ find: 'client', text: 'customer' }, { text: 'Describe the customer goals here.' }]) {
      const after = await apply(body, { ...operation, ...extra });
      expect(after.map(([text]) => text).join('')).toBe('Describe the customer goals here.');
      expect(after.filter(([, prompt]) => !prompt)).toEqual([]);
    }
  });

  it.each([{}, { trackChanges: true }])('is ordinary text once filled (%j)', async (extra) => {
    for (const operation of [{ find: 'Describe the client goals here.', text: 'Cut costs.' }, { text: 'Cut costs' }]) {
      const after = await apply(body, { ...operation, ...extra });
      expect(after.filter(([text]) => /Cut|costs/.test(text)).map(([, prompt]) => prompt)).not.toContain(true);
    }
  });
});

describe('a placeholder beside other text', () => {
  const body = run('Dear ') + run('[Client name]', true) + run(', welcome.');

  it.each(['[Client name]', 'Client name'])('filled by find %s when no word of it stays', async (find) => {
    const after = await apply(body, { find, text: 'Ada' });
    expect(after.find(([text]) => text.includes('Ada'))![1]).toBe(false);
  });

  it('is left alone by an edit of the words around it', async () => {
    const after = await apply(body, { find: 'welcome', text: 'hello' });
    expect(after.find(([, prompt]) => prompt)![0]).toBe('[Client name]');
    expect(after.find(([text]) => text.includes('hello'))![1]).toBe(false);
  });

  it.each([
    [{ find: '[Client name]', text: 'Client Services' }],
    [{ text: 'Dear Client Services, welcome.' }],
  ])('is filled by %j although the value shares a word with the prompt', async (operation) => {
    const after = await apply(body, operation);
    expect(after.filter(([text]) => /Services/.test(text)).map(([, prompt]) => prompt)).toEqual([false]);
  });

  it('does not take in text added after it', async () => {
    const after = await apply(body, { text: 'Dear [Client name] and team, welcome.' });
    expect(after.find(([text]) => text.includes('team'))![1]).toBe(false);
  });
});
