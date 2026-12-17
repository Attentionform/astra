/**
 * Note ids and the order of the note part follow the order of the marks, so readers that take notes by position show the right text.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { validateBuffer } from '@attentionform/ooxml-validator';
import { DocxParser } from '../src/parser';
import { OperationEngine } from '../src/operation-engine';

async function run(parser: DocxParser, operations: unknown[]) {
  const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({ operations: operations as never });
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
}

/** The note texts in the order of the marks of the body, and in the order the note part lists them. */
async function notes(parser: DocxParser, kind: 'footnote' | 'endnote') {
  const bytes = parser.rezip();
  expect((await validateBuffer(bytes)).errors).toEqual([]);
  const zip = new AdmZip(bytes);
  const body = zip.readAsText('word/document.xml');
  const part = zip.readAsText(`word/${kind}s.xml`);
  const listed = [...part.matchAll(new RegExp(`<w:${kind} (?![^>]*w:type)[^>]*w:id="(\\d+)"[^>]*>([\\s\\S]*?)</w:${kind}>`, 'g'))]
    .map((m) => ({ id: m[1], text: [...m[2].matchAll(/NOTE-[a-z]+/g)].map((t) => t[0]).join('') }));
  const marks = [...body.matchAll(new RegExp(`<w:${kind}Reference [^>]*w:id="(\\d+)"`, 'g'))].map((m) => m[1]);
  return { marks, listed, separators: (part.match(/w:type="(?:separator|continuationSeparator)"/g) ?? []).length };
}

const paragraphs = [
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'First paragraph.', id: 'a' },
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Middle paragraph.', id: 'm' },
  { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Last paragraph.', id: 'z' },
];

describe.each(['footnote', 'endnote'] as const)('%s order', (kind) => {
  const note = (anchor: string, text: string, extra: Record<string, unknown> = {}) => ({ action: kind, anchor, text, ...extra });

  it('a note added before an earlier one takes the lower id and is listed first', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await run(parser, [...paragraphs, note('z', 'NOTE-last'), note('a', 'NOTE-first'), note('m', 'NOTE-middle')]);
    const { marks, listed, separators } = await notes(parser, kind);
    expect(listed.map((n) => n.text)).toEqual(['NOTE-first', 'NOTE-middle', 'NOTE-last']);
    expect(marks).toEqual(listed.map((n) => n.id));
    expect(marks.map(Number)).toEqual([...marks.map(Number)].sort((x, y) => x - y));
    expect(separators).toBe(2);
  });

  it('keeps the order when a paragraph with a mark moves, in a later batch', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await run(parser, [...paragraphs, note('a', 'NOTE-first'), note('z', 'NOTE-last')]);
    const reopened = new DocxParser(parser.rezip());
    const ids = (await reopened.getAST()).sections.flatMap((s) => s.nodes).map((n) => n.id);
    await run(reopened, [{ action: 'move', target: ids.at(-1)!, anchor: ids[0], position: 'before' }]);
    const { marks, listed } = await notes(reopened, kind);
    expect(listed.map((n) => n.text)).toEqual(['NOTE-last', 'NOTE-first']);
    expect(marks).toEqual(listed.map((n) => n.id));
  });

  it('renumbers the marks of a tracked insert too', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await run(parser, [...paragraphs, note('z', 'NOTE-last'), note('a', 'NOTE-first', { trackChanges: true })]);
    const { marks, listed } = await notes(parser, kind);
    expect(listed.map((n) => n.text)).toEqual(['NOTE-first', 'NOTE-last']);
    expect(marks).toEqual(listed.map((n) => n.id));
  });
});
