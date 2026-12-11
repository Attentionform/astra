/**
 * Code in composed Markdown reads as code, not as a link: the text keeps the body text colour (no indigo) and takes the style guide's
 * code font, in a fenced block, in inline code, and in inline code inside a table cell. Without a guide (`legacy`) the old fonts stay.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument, createDefaultStyleGuide } from '../../packages/engine/src/internal';

const MARKDOWN = 'Run `astra` now.\n\n```ts\nconst x = 1;\n```\n\n| Cmd | Use |\n| --- | --- |\n| `ls` | list |\n';

async function compose(styleGuide?: unknown) {
  const parser = DocxParser.createNewDocument('blank');
  const result = await composeDocument(parser, MARKDOWN, styleGuide ? { styleGuide: styleGuide as never } : undefined);
  expect(result.success, JSON.stringify(result.errors)).toBe(true);
  return parser.readDocumentXml();
}

/** The properties of the run that holds `text`. */
const runOf = (xml: string, text: string) => xml.match(new RegExp(`<w:r>(?:(?!</w:r>).)*>${text}</w:t></w:r>`))?.[0] ?? '';

describe('code in composed Markdown', () => {
  it('has no indigo and uses the default guide code font', async () => {
    const xml = await compose();
    expect(xml).not.toContain('4338CA');
    for (const text of ['const x = 1;', 'astra', 'ls']) {
      const run = runOf(xml, text);
      expect(run, text).toContain('w:ascii="Consolas"');
      expect(run, text).not.toContain('<w:color');
    }
  });

  it('follows the Code Font of a guide, in a block, inline and in a table cell', async () => {
    const guide = createDefaultStyleGuide();
    guide.typography = { ...guide.typography, codeFont: 'Cascadia Code' };
    const xml = await compose(guide);
    for (const text of ['const x = 1;', 'astra', 'ls']) {
      expect(runOf(xml, text), text).toContain('w:ascii="Cascadia Code"');
    }
  });

  it('keeps the old fonts without a guide', async () => {
    const xml = await compose('legacy');
    expect(runOf(xml, 'astra')).toContain('w:ascii="Courier New"');
    expect(runOf(xml, 'const x = 1;')).toContain('w:ascii="Consolas"');
    expect(xml).not.toContain('4338CA');
  });
});

describe('a guide code font survives export', () => {
  it.each(['Cascadia Code', 'JetBrains Mono', 'Inconsolata', 'Iosevka', 'Hack', 'Monaco', 'Lucida Console'])('%s reads as code', async (font) => {
    const { isMonospaceRun } = await import('../../packages/engine/src/export/markdown');
    const { DOMParser } = await import('@xmldom/xmldom');
    const run = new DOMParser().parseFromString(`<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:rFonts w:ascii="${font}"/></w:rPr><w:t>x</w:t></w:r>`, 'text/xml').documentElement as unknown as Element;
    expect(isMonospaceRun(run)).toBe(true);
  });

  it('a body font is not code', async () => {
    const { isMonospaceRun } = await import('../../packages/engine/src/export/markdown');
    const { DOMParser } = await import('@xmldom/xmldom');
    const run = new DOMParser().parseFromString('<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:rFonts w:ascii="Shackleton Text"/></w:rPr><w:t>x</w:t></w:r>', 'text/xml').documentElement as unknown as Element;
    expect(isMonospaceRun(run)).toBe(false);
  });
});
