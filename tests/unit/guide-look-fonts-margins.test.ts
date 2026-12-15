/**
 * A style guide gives a new built-in template its look: one font pair (Font Family for the body, Heading Font for the title and every heading),
 * widow control and the page margin. Only a key that the guide sets counts, and the built-in default guide changes nothing.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { createDefaultStyleGuide } from '../../packages/engine/src/style-guide/defaults';

const guideOf = (lines: string[]) => parseStyleGuide(`# Style Guide: Probe\n\n${lines.join('\n')}\n`);
const styles = (p: DocxParser): string => p.getZipAdapter().readTextOrNull('word/styles.xml') ?? '';
const styleFont = (xml: string, id: string): string | undefined => new RegExp(`w:styleId="${id}"[^]*?</w:style>`).exec(xml)?.[0].match(/w:rFonts w:ascii="([^"]+)"/)?.[1];
const defaultFont = (xml: string): string | undefined => /<w:rPrDefault>[^]*?w:ascii="([^"]+)"/.exec(xml)?.[1];
const margins = (p: DocxParser): Record<string, number> => {
  // The margins of the last section: the body. A report's cover section has none, so that its band reaches the edges of the paper.
  const m = [...(p.getZipAdapter().readTextOrNull('word/document.xml') ?? '').matchAll(/<w:pgMar ([^>]*)\/>/g)].pop()?.[1] ?? '';
  return Object.fromEntries([...m.matchAll(/w:(\w+)="(-?\d+)"/g)].map((x) => [x[1], Number(x[2])]));
};

describe('guide parsing for the look', () => {
  it('reads Heading Font and lists the keys the guide text sets', () => {
    const { config, warnings } = guideOf(['## Typography', '- Font Family: Georgia', '- Heading Font: Palatino Linotype', '', '## Layout', '- Margin: 0.75in', '- Widow Control: false']);
    expect(warnings).toEqual([]);
    expect(config.typography.headingFont).toBe('Palatino Linotype');
    expect(config.layout.margin).toBe('0.75in');
    expect(config.explicit).toEqual(['layout.margin', 'layout.widowcontrol', 'typography.fontfamily', 'typography.headingfont']);
  });

  it('refuses a margin that is not a preset or a length, with the choices in the note', () => {
    const { config, warnings } = guideOf(['## Layout', '- Margin: roomy']);
    expect(config.layout.margin).toBe('standard');
    expect(warnings.join('\n')).toMatch(/margin 'roomy' is not standard, narrow, wide or a length/);
    expect(guideOf(['## Layout', '- Margin: 9in']).warnings.join('\n')).toMatch(/margin '9in'/);
  });

  it('suggests the right key for a misspelt one', () => {
    const { warnings, config } = guideOf(['## Typography', '- Haeding Font: Georgia', '- Fnt Family: Georgia']);
    expect(warnings.join('\n')).toMatch(/unrecognized key 'Haeding Font'.*did you mean 'Heading Font'\?/);
    expect(warnings.join('\n')).toMatch(/unrecognized key 'Fnt Family'.*did you mean 'Font Family'\?/);
    expect(config.explicit ?? []).not.toContain('typography.haedingfont');
  });
});

describe('new template with a guide', () => {
  it('Font Family alone gives the body and every heading one font, and leaves the code font', () => {
    const { config } = guideOf(['## Typography', '- Font Family: Georgia']);
    const xml = styles(DocxParser.createNewDocument('report', { guide: config }));
    expect(defaultFont(xml)).toBe('Georgia');
    for (const id of ['Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Heading4']) expect(styleFont(xml, id), id).toBe('Georgia');
    expect(styleFont(xml, 'Code')).toBe('Consolas');
  });

  it('Heading Font gives the title and the headings their own font', () => {
    const { config } = guideOf(['## Typography', '- Font Family: Georgia', '- Heading Font: Palatino Linotype', '- Code Font: Fira Code']);
    const xml = styles(DocxParser.createNewDocument('proposal', { guide: config }));
    expect(defaultFont(xml)).toBe('Georgia');
    for (const id of ['Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Heading4']) expect(styleFont(xml, id), id).toBe('Palatino Linotype');
    expect(styleFont(xml, 'Code')).toBe('Fira Code');
    expect(styleFont(xml, 'CodeChar')).toBe('Fira Code');
  });

  it('a guide that sets no font keeps the fonts of the template', () => {
    const { config } = guideOf(['## Palette', '- Primary: #123456']);
    const xml = styles(DocxParser.createNewDocument('report', { guide: config }));
    expect(defaultFont(xml)).toBe('Calibri');
    expect(styleFont(xml, 'Heading1')).toBe('Cambria');
  });

  it('the built-in default guide changes nothing, byte for byte', () => {
    for (const template of ['report', 'novel', 'newsletter']) {
      const plain = DocxParser.createNewDocument(template);
      const guided = DocxParser.createNewDocument(template, { guide: createDefaultStyleGuide() });
      expect(styles(guided), template).toBe(styles(plain));
      expect(margins(guided), template).toEqual(margins(plain));
    }
  });

  it('Widow Control false turns it off in the document defaults; true keeps it on', () => {
    const off = styles(DocxParser.createNewDocument('memo', { guide: guideOf(['## Layout', '- Widow Control: false']).config }));
    expect(off).toMatch(/<w:pPrDefault><w:pPr><w:widowControl w:val="0"\/>/);
    const on = styles(DocxParser.createNewDocument('memo', { guide: guideOf(['## Layout', '- Widow Control: true']).config }));
    expect(on).toMatch(/<w:pPrDefault><w:pPr><w:widowControl\/>/);
  });

  it('Margin narrow, wide and a length reach every side; standard keeps the template margins', () => {
    const at = (value: string, extra: Record<string, unknown> = {}) => margins(DocxParser.createNewDocument('report', { guide: guideOf(['## Layout', `- Margin: ${value}`]).config, ...extra }));
    const plain = margins(DocxParser.createNewDocument('report'));
    expect(at('narrow')).toMatchObject({ top: 720, bottom: 720, left: 720, right: 720, header: 360, footer: 360 });
    expect(at('wide')).toMatchObject({ top: 1440, bottom: 1440, left: 2880, right: 2880, header: 720, footer: 720 });
    expect(at('0.75in')).toMatchObject({ top: 1080, bottom: 1080, left: 1080, right: 1080, header: 540, footer: 540 });
    expect(at('2cm')).toMatchObject({ left: 1134, right: 1134 });
    expect(at('standard')).toEqual(plain);
  });

  it('a margin the caller gives wins over the guide', () => {
    const doc = DocxParser.createNewDocument('report', { guide: guideOf(['## Layout', '- Margin: narrow']).config, page: { margins: '1in' } });
    expect(margins(doc)).toMatchObject({ left: 1440, right: 1440 });
  });

  it('a margin guide keeps the header and footer inside it, and a narrow page still composes', async () => {
    const parser = DocxParser.createNewDocument('report', { guide: guideOf(['## Layout', '- Margin: narrow', '', '## Typography', '- Font Family: Georgia']).config });
    const m = margins(parser);
    expect(m.header).toBeLessThan(m.top);
    expect(m.footer).toBeLessThan(m.bottom);
    const done = await composeDocument(parser, '# Title\n\n## Heading\n\nBody.\n');
    expect(done.success).toBe(true);
  });

  it('composing onto a template made with a font guide still fills its placeholder body', async () => {
    const parser = DocxParser.createNewDocument('report', { guide: guideOf(['## Typography', '- Font Family: Georgia', '- Heading Font: Palatino Linotype']).config });
    const done = await composeDocument(parser, '# My report\n\n## Summary\n\nText.\n');
    expect(done.success).toBe(true);
    const text = parser.getDocumentDom().documentElement.textContent ?? '';
    expect(text).not.toMatch(/Summarise the purpose/);
    expect(text).toMatch(/My report/);
  });
});
