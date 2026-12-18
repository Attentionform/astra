/**
 * UX-10: the italic line under the title is the subtitle, on every template. A template that has a subtitle place (report, proposal,
 * technical-spec) takes it there; one that has none gets a Subtitle paragraph under the title.
 */
import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import '../../packages/engine/src/operation-engine';
import { DocxParser } from '../../packages/engine/src/parser';
import { composeDocument } from '../../packages/engine/src/compose/markdown';

const MD = '# Q3 Review\n\n*Results and next steps*\n\n## Summary\n\nBody text here.\n';
const paragraphsWith = (parser: DocxParser, text: string): string[] =>
  (new AdmZip(parser.rezip()).readAsText('word/document.xml').match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).filter((p) => p.includes(text));
const stylesOf = (paragraph: string): string[] => [...paragraph.matchAll(/w:pStyle w:val="(\w+)"/g)].map((m) => m[1]);

describe.each(['report', 'proposal', 'technical-spec'])('%s has a subtitle place', (name) => {
  it('takes the italic line under the title there, once, as a Subtitle', async () => {
    const parser = DocxParser.createNewDocument(name as never);
    const result = await composeDocument(parser, MD);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const found = paragraphsWith(parser, 'Results and next steps');
    expect(found).toHaveLength(1);
    expect(stylesOf(found[0])).toEqual(['Subtitle']);
    expect(found[0]).not.toContain('Placeholder');
    // The place is the cover's, before the body: the body holds the section and its text.
    const doc = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    expect(doc.indexOf('Results and next steps')).toBeLessThan(doc.indexOf('Body text here.'));
  });

  it('a Word-saved copy takes it too', async () => {
    const parser = new DocxParser(readFileSync(join(__dirname, '../../packages/engine/tests/fixtures/word-saved', `${name}.docx`)));
    const result = await composeDocument(parser, MD);
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(result.warnings.filter((w) => w.startsWith('TEMPLATE_'))).toEqual([]);
    const found = paragraphsWith(parser, 'Results and next steps');
    expect(found).toHaveLength(1);
    expect(stylesOf(found[0])).toEqual(['Subtitle']);
  });
});

describe.each(['memo', 'invoice', 'newsletter', 'research-paper', 'research-paper-two-column'])('%s has no subtitle place', (name) => {
  it('gets a Subtitle paragraph under the title', async () => {
    const parser = DocxParser.createNewDocument(name as never);
    expect((await composeDocument(parser, MD)).success).toBe(true);
    const found = paragraphsWith(parser, 'Results and next steps');
    expect(found).toHaveLength(1);
    expect(stylesOf(found[0])).toEqual(['Subtitle']);
  });
});

describe('what is not a subtitle', () => {
  it('an italic line that is not alone, or is not under the title, stays a paragraph', async () => {
    const parser = DocxParser.createNewDocument('report');
    expect((await composeDocument(parser, '# Q3 Review\n\nSome *emphasised* words.\n\n*Not under the title*\n')).success).toBe(true);
    for (const text of ['Some ', 'Not under the title']) expect(stylesOf(paragraphsWith(parser, text)[0] ?? '')).not.toContain('Subtitle');
    // The place is still waiting for words.
    expect(new AdmZip(parser.rezip()).readAsText('word/document.xml')).toContain('[Subtitle: one line that says what the report covers]');
  });

  it('a subtitle in the front matter wins, and the italic line stays a paragraph', async () => {
    const parser = DocxParser.createNewDocument('report');
    expect((await composeDocument(parser, '---\ntitle: Q3 Review\nsubtitle: From the front matter\n---\n\n*Results and next steps*\n\nBody.\n')).success).toBe(true);
    expect(paragraphsWith(parser, 'From the front matter')).toHaveLength(1);
  });
});
