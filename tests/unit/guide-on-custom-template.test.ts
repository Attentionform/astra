/**
 * A guide on top of a Word file used as a template (A24). Without a guide the file keeps its own look; with one the guide wins for the keys its text sets,
 * the other styles stay as the file has them, and the result lists the styles the guide changed.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, composeDocument } from '../../packages/engine/src/internal';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';

const guideOf = (lines: string[]) => parseStyleGuide(['# Style Guide: Test', '', ...lines].join('\n')).config;
const styleBlock = (xml: string, id: string): string => new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`).exec(xml)?.[0] ?? '';
const stylesXml = (p: DocxParser): string => new AdmZip(p.rezip()).getEntry('word/styles.xml')!.getData().toString('utf8');

function companyFile(): DocxParser {
  return DocxParser.createFromTemplateFile(DocxParser.createNewDocument('report').rezip());
}

describe('a guide on a Word file used as a template', () => {
  it('without a guide the styles of the file stay untouched', async () => {
    const p = companyFile();
    const before = stylesXml(p);
    const res = await composeDocument(p, '# Plan\n\n## Risks\n\nBody.\n');
    expect(res.success).toBe(true);
    expect(stylesXml(p)).toBe(before);
    expect((res.warnings ?? []).join(' ')).not.toMatch(/guide changed/i);
  });

  it('with a guide the result names the styles it changed and only those', async () => {
    const p = companyFile();
    const before = stylesXml(p);
    const res = await composeDocument(p, '# Plan\n\n## Risks\n\nBody.\n', {
      styleGuide: guideOf(['## Palette', '- Primary: #7A1F3D', '', '## Typography', '- Heading Font: Georgia']),
    });
    expect(res.success).toBe(true);
    const note = (res.warnings ?? []).find((w) => /guide changed/i.test(w));
    expect(note, JSON.stringify(res.warnings)).toBeTruthy();
    expect(note).toMatch(/Heading 1 \((colour, font|font, colour)\)/);
    expect(note).toMatch(/Heading 2 \(font\)/);
    expect(note).toMatch(/every other style stays as the file has it/i);
    const after = stylesXml(p);
    expect(styleBlock(after, 'Heading1')).not.toBe(styleBlock(before, 'Heading1'));
    expect(styleBlock(after, 'Normal')).toBe(styleBlock(before, 'Normal'));
    expect(styleBlock(after, 'Title')).toBe(styleBlock(before, 'Title'));
  });

  it('a second compose with the same guide changes nothing and says nothing', async () => {
    const p = companyFile();
    const guide = guideOf(['## Palette', '- Primary: #7A1F3D']);
    await composeDocument(p, '# One\n', { styleGuide: guide });
    const res = await composeDocument(p, '# Two\n', { styleGuide: guide });
    expect((res.warnings ?? []).join(' ')).not.toMatch(/guide changed/i);
  });
});
