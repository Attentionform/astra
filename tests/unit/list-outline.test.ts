/** Numbered headings: the outline numbering 1, 1.1, 1.1.1 (C11). */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Document } from '../../packages/engine/src/index';
import { inEveryLayer } from '../helpers/layers';

const heading = (id: string, level: number, text: string): object[] => [
  { action: 'insert', type: 'paragraph', anchor: 'end', text, id },
  { action: 'namedStyle', operation: 'apply', styleName: `Heading ${level}`, target: id },
];
const report = [...heading('a', 1, 'Introduction'), ...heading('b', 2, 'Scope'), ...heading('c', 1, 'Method')];
const numbered = { action: 'list', operation: 'create', listType: 'outline', target: ['a', 'b', 'c'] };

const parts = async (operations: unknown[]): Promise<{ body: string; numbering: string; markdown: string }> => {
  const doc = await Document.create();
  await doc.batch(operations as never);
  const zip = new AdmZip(await doc.toBuffer());
  return { body: zip.getEntry('word/document.xml')!.getData().toString('utf8'), numbering: zip.getEntry('word/numbering.xml')!.getData().toString('utf8'), markdown: await doc.toMarkdown() };
};
/** `[numId, ilvl]` of each paragraph that has a number. */
const numbers = (body: string): string[] => [...body.matchAll(/<w:numPr><w:ilvl w:val="(\d)"\/><w:numId w:val="(\d+)"\/>/g)].map((m) => `${m[2]}:${m[1]}`);
/** The level texts of the definition that a numId points to. */
const levelTexts = (numbering: string, numId: string): string[] => {
  const abs = new RegExp(`<w:num [^>]*w:numId="${numId}"[^>]*><w:abstractNumId w:val="(\\d+)"/>`).exec(numbering)![1];
  const definition = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${abs}".*?</w:abstractNum>`, 's').exec(numbering)![0];
  return [...definition.matchAll(/<w:lvlText w:val="([^"]*)"/g)].map((m) => m[1]);
};

describe('list create with listType outline', () => {
  it('numbers headings at the level of their heading style', async () => {
    const { body, numbering } = await parts([...report, numbered]);
    const [a, b, c] = numbers(body);
    const numId = a.split(':')[0];
    expect([a, b, c]).toEqual([`${numId}:0`, `${numId}:1`, `${numId}:0`]);
    expect(levelTexts(numbering, numId).slice(0, 3)).toEqual(['%1', '%1.%2', '%1.%2.%3']);
    expect(body).not.toContain('w:contextualSpacing');
  });

  it('a level that is given wins over the heading style', async () => {
    const { body } = await parts([...report, { ...numbered, target: 'a', level: 3 }]);
    expect(numbers(body)[0]).toMatch(/:2$/);
  });

  it('a later call goes on in the same numbering, and a numbered list does not take it', async () => {
    const { body, numbering } = await parts([
      ...report, { ...numbered, target: ['a'] }, { ...numbered, target: ['c'] },
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'item', id: 'i' },
      { action: 'list', operation: 'create', listType: 'numbered', target: 'i' },
    ]);
    const [a, c, item] = numbers(body).map((n) => n.split(':')[0]);
    expect(c).toBe(a);
    expect(item).not.toBe(a);
    expect(levelTexts(numbering, item)[0]).toBe('%1.');
  });

  it('start gives the first number', async () => {
    const { numbering, body } = await parts([...report, { ...numbered, start: 4 }]);
    const numId = numbers(body)[0].split(':')[0];
    expect(numbering).toMatch(new RegExp(`<w:num [^>]*w:numId="${numId}"[^>]*>.*?<w:lvlOverride[^>]*w:ilvl="0"[^>]*><w:startOverride[^>]*w:val="4"`, 's'));
  });

  it('numbered headings stay headings in Markdown and HTML', async () => {
    const { markdown } = await parts([...report, numbered]);
    expect(markdown).toMatch(/^# Introduction$/m);
    expect(markdown).toMatch(/^## Scope$/m);
    const doc = await Document.create();
    await doc.batch([...report, numbered] as never);
    const html = await doc.toHtml();
    expect(html).toMatch(/<h2[^>]*>Scope<\/h2>/);
    expect(html).not.toContain('<li');
  });

  it('is the same through every layer', async () => {
    const out = await inEveryLayer([...report, numbered]);
    expect(numbers(out.cli)).toHaveLength(3);
    expect(out.mcp).toBe(out.cli);
    expect(out.toolkit).toBe(out.cli);
    expect(out.document).toBe(out.cli);
  });
});
