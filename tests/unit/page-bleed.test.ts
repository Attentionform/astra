import { describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine } from '../../packages/engine/src';

const run = (parser: DocxParser, operations: unknown[]) => new OperationEngine(parser.readAST(), parser).executeBatchSync({ operations } as never);
const text = (parser: DocxParser, name: string): string => new AdmZip(parser.rezip()).readAsText(name);
const margins = (parser: DocxParser): string[] => [...text(parser, 'word/document.xml').matchAll(/<w:pgMar [^>]*\/>/g)].map((m) => m[0]);

describe('pageSetup bleed', () => {
  it('sets every margin to 0 and gives the section a header and a footer of one point', () => {
    const parser = DocxParser.createNewDocument('blank');
    expect(run(parser, [{ action: 'pageSetup', bleed: true }]).success).toBe(true);
    for (const side of ['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter']) expect(margins(parser)[0]).toContain(`w:${side}="0"`);
    const parts = new AdmZip(parser.rezip()).getEntries().map((e) => e.entryName).filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n));
    expect(parts).toHaveLength(2);
    for (const part of parts) expect(text(parser, part)).toContain('w:line="20" w:lineRule="exact"');
  });

  it('changes only the section it names and leaves the header of the other section as it is', () => {
    const parser = DocxParser.createNewDocument('blank');
    const result = run(parser, [
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Cover' },
      { action: 'insert', type: 'sectionBreak', anchor: 'end', breakType: 'nextPage' },
      { action: 'headerFooter', operation: 'set', targetType: 'header', sectionIndex: 2, text: 'Running title' },
      { action: 'pageSetup', sectionIndex: 1, bleed: true },
    ]);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const [cover, body] = margins(parser);
    expect(cover).toContain('w:top="0"');
    expect(body).not.toContain('w:top="0"');
    const headers = new AdmZip(parser.rezip()).getEntries().map((e) => e.entryName).filter((n) => /^word\/header\d*\.xml$/.test(n));
    expect(headers.map((n) => text(parser, n)).some((x) => x.includes('Running title'))).toBe(true);
    expect(headers.map((n) => text(parser, n)).some((x) => x.includes('w:line="20"'))).toBe(true);
  });

  it('refuses to replace a header or a footer of the section that has words in it, and changes nothing; bleed again over its own spacer is fine', () => {
    for (const targetType of ['header', 'footer'] as const) {
      const parser = DocxParser.createNewDocument('blank');
      expect(run(parser, [{ action: 'headerFooter', operation: 'set', targetType, sectionIndex: 1, text: 'Keep me' }]).success).toBe(true);
      const before = text(parser, 'word/document.xml');
      const refused = run(parser, [{ action: 'pageSetup', bleed: true }]);
      expect(refused.success).toBe(false);
      expect(JSON.stringify(refused.errors)).toMatch(new RegExp(`bleed would replace the ${targetType} of section 1`));
      expect(text(parser, 'word/document.xml')).toBe(before);
    }
    const parser = DocxParser.createNewDocument('blank');
    expect(run(parser, [{ action: 'pageSetup', bleed: true }]).success).toBe(true);
    expect(run(parser, [{ action: 'pageSetup', bleed: true }]).success).toBe(true);
  });

  it('gives no printer warning when all four margins are 0, and keeps it for one small margin', () => {
    const parser = DocxParser.createNewDocument('blank');
    const zero = run(parser, [{ action: 'pageSetup', margins: { top: 0, bottom: 0, left: 0, right: 0 } }]);
    expect(JSON.stringify(zero)).not.toContain('printer may clip');
    const one = run(parser, [{ action: 'pageSetup', margins: { top: '0.1in' } }]);
    expect(JSON.stringify(one)).toContain('printer may clip');
  });

  it('refuses margins in the same call, and a bleed that is not true', () => {
    const parser = DocxParser.createNewDocument('blank');
    expect(run(parser, [{ action: 'pageSetup', bleed: true, margins: '1in' }]).success).toBe(false);
    expect(run(parser, [{ action: 'pageSetup', bleed: false }]).success).toBe(false);
  });
});
