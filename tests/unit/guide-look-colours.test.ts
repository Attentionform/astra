/**
 * The palette of a guide gives a new built-in template its colours: Primary is the accent (cover rule, title, Heading 1, links, table rule),
 * Secondary is Heading 2, Neutral Dark the body text, Neutral Light the fill of code and banded rows, Accent the callout. A colour that cannot be
 * read on white is darkened to 4.5:1 and a note names both colours and the ratio. A key the guide leaves out keeps the colour of the template.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument, validateDocxBuffer } from '../../packages/engine/src/internal';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { applyGuideHeadingStyles } from '../../packages/engine/src/style-guide/apply-headings';
import { contrast } from '../../packages/engine/src/templates/design';

const guideOf = (lines: string[]) => parseStyleGuide(`# Style Guide: Probe\n\n${lines.join('\n')}\n`).config;
const palette = (lines: string[]) => guideOf(['## Palette', ...lines]);
const part = (p: DocxParser, name: string): string => p.getZipAdapter().readTextOrNull(name) ?? '';
const styleBlock = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}"[^]*?</w:style>`).exec(xml)?.[0] ?? '';
const colorOf = (block: string): string | undefined => /<w:color w:val="([0-9A-Fa-f]{6})"/.exec(block)?.[1];

describe('palette in a new template', () => {
  it('Primary is the accent: Heading 1, title, links, cover band and the rule under table headers', () => {
    const p = DocxParser.createNewDocument('report', { guide: palette(['- Primary: #7A1F3D']) });
    const styles = part(p, 'word/styles.xml');
    expect(colorOf(styleBlock(styles, 'Heading1'))).toBe('7A1F3D');
    expect(colorOf(styleBlock(styles, 'Title'))).toBe('7A1F3D');
    expect(colorOf(styleBlock(styles, 'Hyperlink'))).toBe('7A1F3D');
    // The cover band of the report is filled with the accent.
    expect(part(p, 'word/document.xml')).toMatch(/<w:shd [^>]*w:fill="7A1F3D"/);
    expect(styles).toMatch(/w:tblStylePr w:type="firstRow">[^]*?w:bottom [^>]*w:color="7A1F3D"/);
    // Heading 2 and the body keep the template's ink.
    expect(colorOf(styleBlock(styles, 'Heading2'))).toBe('1B2430');
  });

  it('Secondary colours Heading 2, Neutral Dark the body text, Neutral Light the fill of code and banded rows', () => {
    const p = DocxParser.createNewDocument('report', { guide: palette(['- Secondary: #1F6F5C', '- Neutral Dark: #202020', '- Neutral Light: #F4F1EA']) });
    const styles = part(p, 'word/styles.xml');
    expect(colorOf(styleBlock(styles, 'Heading2'))).toBe('1F6F5C');
    expect(/<w:rPrDefault>[^]*?<w:color w:val="([0-9A-F]{6})"/.exec(styles)?.[1]).toBe('202020');
    expect(styleBlock(styles, 'Code')).toContain('w:fill="F4F1EA"');
    expect(styles).toMatch(/band2Horz[^]*?w:fill="F4F1EA"/);
  });

  it('Accent colours the callout; without it the callout follows Primary', () => {
    const withAccent = DocxParser.createNewDocument('report', { guide: palette(['- Primary: #7A1F3D', '- Accent: #B45309']) });
    const callout = styleBlock(part(withAccent, 'word/styles.xml'), 'Callout');
    expect(callout).toContain('w:color="B45309"');
    expect(callout).toContain('w:fill="F8EEE6"');
    const without = styleBlock(part(DocxParser.createNewDocument('report', { guide: palette(['- Primary: #7A1F3D']) }), 'word/styles.xml'), 'Callout');
    expect(without).toContain('w:color="7A1F3D"');
  });

  it('a colour that cannot be read on white is darkened to 4.5:1, and the note names both colours and the ratio', () => {
    const p = DocxParser.createNewDocument('report', { guide: palette(['- Primary: #FFD700']) });
    const used = colorOf(styleBlock(part(p, 'word/styles.xml'), 'Heading1'))!;
    expect(used).not.toBe('FFD700');
    expect(contrast(used, 'FFFFFF')).toBeGreaterThanOrEqual(4.5);
    const note = p.newDocumentWarnings.find((w) => w.startsWith('Primary'));
    expect(note).toContain('#FFD700');
    expect(note).toContain(`#${used}`);
    expect(note).toMatch(/1\.4:1 on white, below 4\.5:1/);
  });

  it('a Neutral Light that is too dark for the text keeps the template colour, with a note', () => {
    const p = DocxParser.createNewDocument('report', { guide: palette(['- Neutral Light: #333333']) });
    expect(styleBlock(part(p, 'word/styles.xml'), 'Code')).not.toContain('333333');
    expect(p.newDocumentWarnings.join('\n')).toMatch(/Neutral Light #333333 is too dark for the text #1B2430/);
  });

  it('a guide with no palette key leaves every colour of the template', () => {
    const plain = part(DocxParser.createNewDocument('proposal'), 'word/styles.xml');
    const p = DocxParser.createNewDocument('proposal', { guide: guideOf(['## Layout', '- Widow Control: true']) });
    expect(part(p, 'word/styles.xml')).toBe(plain);
  });

  it('every template builds valid with a full palette', async () => {
    const guide = palette(['- Primary: #7A1F3D', '- Secondary: #1F6F5C', '- Accent: #B45309', '- Neutral Dark: #202020', '- Neutral Light: #F4F1EA']);
    for (const t of ['blank', 'report', 'memo', 'letter', 'proposal', 'invoice', 'technical-spec', 'research-paper', 'novel', 'newsletter']) {
      const p = DocxParser.createNewDocument(t, { guide });
      const valid = await validateDocxBuffer(p.rezip());
      expect(valid.ok, `${t}: ${JSON.stringify(valid.errors)}`).toBe(true);
    }
  });

  it('composing onto a template made with a palette still replaces the placeholder body', async () => {
    const guide = palette(['- Primary: #7A1F3D', '- Neutral Dark: #202020']);
    for (const t of ['memo', 'report', 'proposal', 'newsletter', 'technical-spec', 'research-paper']) {
      const p = DocxParser.createNewDocument(t, { guide });
      const done = await composeDocument(p, '# Quarterly\n\nFirst paragraph of the body.\n');
      expect(done.success, t).toBe(true);
      expect(done.warnings.filter((w) => w.startsWith('TEMPLATE_')), t).toEqual([]);
    }
  });
});

describe('palette in the guide defaults', () => {
  it('Primary gives the table header and Neutral Light the banded rows, unless the guide names them', () => {
    const a = palette(['- Primary: #7A1F3D', '- Neutral Light: #F4F1EA']);
    expect(a.tables.headerFill).toBe('7A1F3D');
    expect(a.tables.alternatingFill).toBe('F4F1EA');
    const b = guideOf(['## Palette', '- Primary: #7A1F3D', '', '## Tables', '- Header Fill: #111111']);
    expect(b.tables.headerFill).toBe('111111');
    const c = guideOf(['## Typography', '- Font Family: Georgia']);
    expect(c.tables.headerFill).toBe('1E3A8A');
  });

  it('a guide that sets Primary and Secondary colours Heading 1 and 2 of an existing document, made readable', () => {
    const p = DocxParser.createNewDocument('blank');
    const dom = p.getStylesDom()!;
    applyGuideHeadingStyles(dom, palette(['- Primary: #FFD700', '- Secondary: #1F6F5C']));
    const xml = dom.toString();
    expect(contrast(colorOf(styleBlock(xml, 'Heading1'))!, 'FFFFFF')).toBeGreaterThanOrEqual(4.5);
    expect(colorOf(styleBlock(xml, 'Heading2'))).toBe('1F6F5C');
  });

  it('a heading colour the guide names wins over Primary', () => {
    const p = DocxParser.createNewDocument('blank');
    const dom = p.getStylesDom()!;
    applyGuideHeadingStyles(dom, guideOf(['## Palette', '- Primary: #7A1F3D', '', '## Typography', '- Heading 1: #222222, bold']));
    expect(colorOf(styleBlock(dom.toString(), 'Heading1'))).toBe('222222');
  });
});

describe('links follow the Hyperlink style of the document', () => {
  const linkColours = (p: DocxParser): string[] => Array.from(p.getDocumentDom().getElementsByTagName('w:hyperlink')).map((h) => /<w:color w:val="([0-9A-F]{6})"/.exec(h.toString())?.[1] ?? '');
  it('a link composed into a template made with a Primary takes that colour, and a link in a plain template takes the template accent', async () => {
    const md = 'Read the [report](https://example.com/r).\n';
    const wine = DocxParser.createNewDocument('memo', { guide: palette(['- Primary: #7A1F3D']) });
    expect((await composeDocument(wine, md)).success).toBe(true);
    expect(linkColours(wine)).toEqual(['7A1F3D']);
  });
  it('a document without a Hyperlink style keeps the usual blue', async () => {
    const p = DocxParser.createNewDocument('memo');
    const style = Array.from(p.getStylesDom()!.getElementsByTagName('w:style')).find((s) => s.getAttribute('w:styleId') === 'Hyperlink');
    style?.parentNode?.removeChild(style);
    expect((await composeDocument(p, 'Read the [report](https://example.com/r).\n')).success).toBe(true);
    expect(linkColours(p)).toEqual(['0066CC']);
  });
});
