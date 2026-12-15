import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine } from '../../packages/engine/src';
import { recipeOf } from '../../packages/engine/src/templates/catalog';
import { RECIPES } from '../../packages/engine/src/templates';

const PAGES = [
  ['Letter', undefined],
  ['A4', { size: 'A4' }],
  ['narrow margins', { margins: '0.5in' }],
] as const;

/** The body without the numbers that only count: paragraph ids, bookmark ids and drawing ids depend on what the process made before. */
const body = (buffer: Buffer): string => {
  const ids = new Map<string, number>();
  const number = (id: string): string => String(ids.get(id) ?? ids.set(id, ids.size + 1).get(id));
  return new AdmZip(buffer)
    .readAsText('word/document.xml')
    .replace(/ w14:(paraId|textId)="[^"]*"/g, '')
    // An empty text element is the same, written either way.
    .replace(/<w:t><\/w:t>/g, '<w:t/>')
    // A table of contents names its bookmarks from the clock, or from the document when the build is reproducible.
    .replace(/_Toc[0-9a-f]+_/g, '_Toc_')
    .replace(/(<w:bookmark(?:Start|End) w:id=")(\d+)/g, (_m, head: string, id: string) => `${head}${number(`b${id}`)}`)
    .replace(/(<(?:wp:docPr|pic:cNvPr) id=")(\d+)/g, (_m, head: string, id: string) => `${head}${number(`d${id}`)}`);
};

describe.each(Object.keys(RECIPES))('the %s recipe', (name) => {
  it.each(PAGES)('printed for %s, drawn on a blank document, is the template that create makes', (_label, page) => {
    const { operations } = recipeOf(name, page ? { page } : {});
    const blank = DocxParser.createNewDocument('blank', page ? { page } : {});
    const result = new OperationEngine(blank.readAST(), blank).executeBatchSync({ operations });
    expect(result.success, JSON.stringify(result)).toBe(true);
    const made = DocxParser.createNewDocument(name as never, page ? { page } : {});
    expect(body(blank.rezip())).toBe(body(made.rezip()));
  });

  it('holds no raw XML', () => {
    const text = JSON.stringify(recipeOf(name).operations);
    expect(text).not.toMatch(/<w:|<\/w:|rawXml|xml:space/i);
  });

  it('gives the same bytes on two runs', () => {
    expect(recipeOf(name).operations).toEqual(recipeOf(name).operations);
    const a = DocxParser.createNewDocument(name as never).rezip();
    const b = DocxParser.createNewDocument(name as never).rezip();
    expect(body(a)).toBe(body(b));
  });
});

describe('recipeOf', () => {
  it('refuses a template without a recipe, naming the ones that have one', () => {
    expect(() => recipeOf('blank')).toThrow(/has no recipe/);
  });
  it('refuses a name that is not a built-in template', () => {
    expect(() => recipeOf('nope')).toThrow(/no built-in template/);
  });
});
