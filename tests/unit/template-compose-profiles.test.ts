/**
 * Composing Markdown onto a built-in template keeps what the template's design needs:
 * - novel: the body starts on a chapter page under a chapter heading (kept when the Markdown has none of its own), and paragraphs take the
 *   manuscript body style (first-line indent, double spacing);
 * - proposal: the Acceptance heading stays above the signature block;
 * - research-paper: composed Heading 1 and Heading 2 are numbered like the template's own sections.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';

interface Para { style: string; text: string; numbered: string | null }

async function paragraphs(template: string, markdown: string): Promise<Para[]> {
  const parser = DocxParser.createNewDocument(template as never);
  const result = await composeDocument(parser, markdown);
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  const xml = parser.readDocumentXml();
  return (xml.slice(xml.indexOf('<w:body>')).match(/<w:p\b[^>]*>[^]*?<\/w:p>/g) ?? []).map((p) => ({
    style: p.match(/<w:pStyle w:val="([^"]+)"/)?.[1] ?? 'Normal',
    text: [...p.matchAll(/<w:t\b[^>]*>([^<]*)</g)].map((m) => m[1]).join(''),
    numbered: p.match(/<w:numPr><w:ilvl w:val="(\d)"\/><w:numId w:val="(\d+)"\/>/)?.slice(1).join(':') ?? null,
  }));
}

const after = (list: Para[], text: string) => list.slice(list.findIndex((p) => p.text === text) + 1);

describe('novel', () => {
  it('keeps the chapter heading when the Markdown has none, and styles the paragraphs as manuscript text', async () => {
    const list = await paragraphs('novel', '# The Long Road\n\nOnce upon a time.\n\nA second paragraph.\n');
    const rest = after(list, '[Approximate word count]');
    expect(rest.map((p) => [p.style, p.text])).toEqual([
      ['Heading1', 'Chapter One'],
      ['BodyText', 'Once upon a time.'],
      ['BodyText', 'A second paragraph.'],
    ]);
    expect(list.some((p) => /Begin the chapter here/.test(p.text))).toBe(false);
  });

  it('uses the chapter heading of the Markdown instead of the kept one', async () => {
    const list = await paragraphs('novel', '# The Long Road\n\n## The Beginning\n\nOnce upon a time.\n\n## The Middle\n\nLater.\n');
    const rest = after(list, '[Approximate word count]');
    expect(rest.map((p) => [p.style, p.text])).toEqual([
      ['Heading1', 'The Beginning'],
      ['BodyText', 'Once upon a time.'],
      ['Heading1', 'The Middle'],
      ['BodyText', 'Later.'],
    ]);
  });

  it('leaves no body when only a title is composed', async () => {
    const list = await paragraphs('novel', '# The Long Road\n');
    expect(after(list, '[Approximate word count]')).toEqual([]);
  });

  it('other templates keep plain paragraphs', async () => {
    const list = await paragraphs('report', '# T\n\n## Part\n\nText.\n');
    expect(list.find((p) => p.text === 'Text.')!.style).toBe('Normal');
  });
});

describe('proposal', () => {
  it('keeps the Acceptance heading between the composed body and the signature block', async () => {
    const list = await paragraphs('proposal', '# Offer\n\n## Scope\n\nWe will build it.\n');
    const texts = list.map((p) => p.text);
    const scope = texts.indexOf('We will build it.');
    const acceptance = texts.indexOf('Acceptance');
    const client = texts.indexOf('For the client');
    expect(scope).toBeGreaterThan(-1);
    expect(acceptance).toBeGreaterThan(scope);
    expect(client).toBeGreaterThan(acceptance);
    expect(list[acceptance]!.style).toBe('Heading1');
  });

  it('a title-only compose still keeps the Acceptance heading', async () => {
    const list = await paragraphs('proposal', '# Offer\n');
    expect(list.map((p) => p.text)).toContain('Acceptance');
  });
});

describe('research-paper', () => {
  it('numbers composed Heading 1 and Heading 2 like the template sections', async () => {
    const list = await paragraphs('research-paper', '# A Study\n\n## Background\n\nText.\n\n### Prior work\n\nMore.\n\n## Method\n\nHow.\n');
    const heads = list.filter((p) => ['Background', 'Prior work', 'Method'].includes(p.text));
    expect(heads.map((p) => [p.text, p.style, p.numbered !== null])).toEqual([
      ['Background', 'Heading1', true],
      ['Prior work', 'Heading2', true],
      ['Method', 'Heading1', true],
    ]);
    // Level 0 for Heading 1 and level 1 for Heading 2, of one list.
    expect(heads.map((p) => p.numbered!.split(':')[0])).toEqual(['0', '1', '0']);
    expect(new Set(heads.map((p) => p.numbered!.split(':')[1])).size).toBe(1);
  });

  it('does not number headings of other templates', async () => {
    const list = await paragraphs('report', '# T\n\n## Part\n\nText.\n');
    expect(list.find((p) => p.text === 'Part')!.numbered).toBeNull();
  });
});
