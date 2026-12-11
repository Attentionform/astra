/**
 * The colour pairs of a guide have to be readable. A pair that is not gets a note that names both colours, the ratio and the colour used
 * (when the engine picks another colour), and the `guide-contrast` rule of the linter reports it again at save and validate.
 */
import { describe, it, expect } from 'vitest';
import { DocxParser, composeDocument, listBundledGuides, resolveStyleGuide } from '../../packages/engine/src/internal';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { lintDocumentStyle, STYLE_WARNING_RULES } from '../../packages/engine/src/style-guide/lint';
import { guideContrastFindings } from '../../packages/engine/src/style-guide/guide-contrast';
import { contrastRatio, headerTextChoice } from '../../packages/engine/src/operations/table';

const parse = (lines: string[]) => parseStyleGuide(`# Style Guide: Probe\n\n${lines.join('\n')}\n`);

describe('table header pair', () => {
  it('a header text that does not read on the fill is named in a note, with the colour used', () => {
    const { warnings } = parse(['## Tables', '- Header Fill: #FFFF99', '- Header Text: #FFFFFF']);
    const note = warnings.find((w) => w.startsWith('Header Text'));
    expect(note).toBeDefined();
    expect(note).toContain('#FFFFFF');
    expect(note).toContain('#FFFF99');
    expect(note).toMatch(/has a contrast of 1\.\d:1 on Header Fill #FFFF99, below 4\.5:1/);
    expect(note).toMatch(/table headers use #000000 \(20\.0:1\)/);
  });

  it('a header text that the guide never named is chosen without a note, even on a fill it cannot read on', () => {
    expect(parse(['## Tables', '- Header Fill: #FFFF99']).warnings).toEqual([]);
    expect(parse(['## Palette', '- Primary: #FFD700']).warnings).toEqual([]);
  });

  it('a pair that reads gives no note, and neither does the built-in default', () => {
    expect(parse(['## Tables', '- Header Fill: #1E3A8A', '- Header Text: #FFFFFF']).warnings).toEqual([]);
    expect(resolveStyleGuide('default').warnings).toEqual([]);
  });

  it('chooses the dark text, the guide text, or the better of white and black', () => {
    expect(headerTextChoice('FFFF99', 'FFFFFF')).toEqual({ text: undefined, changed: true });
    expect(headerTextChoice('FFFF99', '222222')).toEqual({ text: undefined, changed: false });
    expect(headerTextChoice('1E3A8A', 'FFFFFF')).toEqual({ text: 'FFFFFF', changed: false });
    expect(headerTextChoice('1E3A8A', '222222')).toEqual({ text: 'FFFFFF', changed: true });
    const mid = headerTextChoice('555555', '666666');
    expect(mid).toEqual({ text: 'FFFFFF', changed: true });
    expect(contrastRatio('FFFFFF', '555555')).toBeGreaterThan(contrastRatio('666666', '555555'));
  });

  it('a composed table follows the choice: the guide text on a dark fill, none on a light one, and white when the guide text does not read', async () => {
    const run = async (lines: string[]): Promise<string> => {
      const parser = DocxParser.createNewDocument('blank');
      const done = await composeDocument(parser, '| A | B |\n| --- | --- |\n| 1 | 2 |\n', { styleGuide: parse(lines).config });
      expect(done.success).toBe(true);
      return parser.getDocumentDom().getElementsByTagName('w:tr')[0].toString();
    };
    expect(await run(['## Tables', '- Header Fill: #1E3A8A', '- Header Text: #FFFFFF'])).toMatch(/<w:color w:val="FFFFFF"/);
    expect(await run(['## Tables', '- Header Fill: #FFFF99', '- Header Text: #FFFFFF'])).not.toMatch(/<w:color w:val="FFFFFF"/);
    expect(await run(['## Tables', '- Header Fill: #1E3A8A', '- Header Text: #222222'])).toMatch(/<w:color w:val="FFFFFF"/);
  });
});

describe('the guide-contrast rule', () => {
  it('is one of the rules, and reports a heading colour that does not read on white', () => {
    expect(STYLE_WARNING_RULES).toContain('guide-contrast');
    const { config } = parse(['## Typography', '- Heading 1: #FFD700, bold']);
    const found = lintDocumentStyle({ sections: [] } as never, config).filter((w) => w.rule === 'guide-contrast');
    expect(found).toHaveLength(1);
    expect(found[0].message).toMatch(/Heading 1 #FFD700 has a contrast of 1\.4:1 on white, below 4\.5:1; choose a darker colour/);
  });

  it('reports Primary, Secondary and Neutral Dark only when the guide sets them', () => {
    // Primary gives the table header fill, but the guide never named a header text, so there is no note about the pair.
    const found = guideContrastFindings(parse(['## Palette', '- Primary: #FFD700', '- Secondary: #FFFF99']).config);
    expect(found).toHaveLength(2);
    expect(found.some((m) => m.startsWith('Header Text'))).toBe(false);
    expect(guideContrastFindings(parse(['## Typography', '- Font Family: Georgia']).config)).toEqual([]);
  });

  it('every bundled guide reads', () => {
    for (const name of listBundledGuides()) expect(guideContrastFindings(resolveStyleGuide(name).config), name).toEqual([]);
  });
});

describe('Preferred Themes', () => {
  it('was removed: it is ignored, with a note that names what to use instead', () => {
    const { config, warnings } = parse(['## Callouts', '- Default Theme: amber', '- Preferred Themes: slate, emerald']);
    expect(config.callouts.defaultTheme).toBe('amber');
    expect('preferredThemes' in config.callouts).toBe(false);
    expect(config.explicit).not.toContain('callouts.preferredthemes');
    expect(warnings.join('\n')).toMatch(/'Preferred Themes' was removed.*'Default Theme'.*per-tag themes/);
  });
});
