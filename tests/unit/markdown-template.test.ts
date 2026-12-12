/** A Markdown template: front matter names the base and the variables, the body uses them as {{name}} (A23, UX-9). */
import { describe, it, expect } from 'vitest';
import { readMarkdownTemplate } from '../../packages/engine/src/compose/markdown-template';
import { loadMarkdownTemplate } from '../../packages/engine/src/compose/markdown-template-file';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { DocxParser } from '../../packages/engine/src/parser';
import AdmZip from 'adm-zip';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const QUARTERLY = '---\ntemplate: report\nstyle-guide: corporate\ntitle: Review {{quarter}}\nquarter: Q1\nclient:\n---\n\n## Summary\n\nSales for {{client}} in {{ quarter }}.\n\n`{{kept}}`\n\n```\n{{kept}}\n```\n';

describe('readMarkdownTemplate', () => {
  it('takes the base, the guide and the defaults from the front matter', () => {
    const read = readMarkdownTemplate(QUARTERLY, { client: 'Acme' });
    expect(read.template).toBe('report');
    expect(read.styleGuide).toBe('corporate');
    expect(read.markdown).toContain('Sales for Acme in Q1.');
    expect(read.markdown).toContain('title: "Review Q1"');
    expect(read.markdown).toContain('client: "Acme"');
    expect(read.markdown).not.toContain('style-guide');
    expect(read.unfilled).toEqual([]);
  });

  it('lets a given value win over the default, and leaves code as written', () => {
    const read = readMarkdownTemplate(QUARTERLY, { Quarter: 'Q4' });
    expect(read.markdown).toContain('in Q4.');
    expect(read.markdown).toContain('`{{kept}}`');
    expect(read.markdown).toContain('```\n{{kept}}\n```');
  });

  it('writes a variable with no value as a placeholder, and names it', () => {
    const read = readMarkdownTemplate(QUARTERLY);
    expect(read.unfilled).toEqual(['client']);
    expect(read.markdown).toContain('Sales for \\[client\\] in Q1.');
  });

  it('writes a value as text, not as Markdown', () => {
    const read = readMarkdownTemplate('{{a}} and {{b}}\n', { a: '# not a heading', b: '*plain* [x](y)' });
    expect(read.markdown.endsWith('\n\\# not a heading and \\*plain\\* \\[x\\](y)\n')).toBe(true);
  });

  it('reads a file without front matter', () => {
    const read = readMarkdownTemplate('Hello {{name}}\n', { name: 'Sam' });
    expect(read.template).toBeUndefined();
    expect(read.markdown.endsWith('\nHello Sam\n')).toBe(true);
  });
});

describe('composing a Markdown template', () => {
  const make = async (source: string, given: Record<string, string>) => {
    const read = readMarkdownTemplate(source, given);
    const parser = DocxParser.createNewDocument((read.template ?? 'blank') as never);
    const result = await composeDocument(parser, read.markdown, { templateVariables: read });
    expect(result.errors).toEqual([]);
    const xml = new AdmZip(parser.rezip()).readAsText('word/document.xml');
    return { result, xml, left: (result.placeholdersRemaining ?? []).map((p) => p.text) };
  };

  it('fills the body and the cover, and leaves a variable without a value as a placeholder', async () => {
    const { xml, left, result } = await make(QUARTERLY, {});
    expect(xml).toContain('Review Q1');
    // The client of the body is the client of the cover: one label, so one fill reaches both.
    expect(left.filter((label) => label === '[Client or audience]')).toHaveLength(2);
    expect(left).not.toContain('[client]');
    expect(left.join(' ')).not.toContain('[Report title]');
    expect(result.warnings.join(' ')).not.toMatch(/quarter|front matter/);
    expect(xml).toContain('{{kept}}');
  });

  it('marks a variable without a value in a table cell and on a blank document', async () => {
    const { left } = await make('| who |\n|---|\n| {{owner name}} |\n\nBy {{team}}.\n', {});
    expect(left).toContain('[team]');
  });

  it('warns once about a given name that nothing uses', async () => {
    const { result } = await make('Hello {{name}}.\n', { name: 'Sam', nmae: 'x' });
    expect(result.warnings.filter((w) => w.includes('"nmae"'))).toHaveLength(1);
  });
});

describe('the files a template names', () => {
  it('are read from its folder, and from nowhere else unless allowed', () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-md-template-'));
    const file = path.join(folder, 't.md');
    fs.writeFileSync(file, '---\ntemplate: ../elsewhere.docx\n---\nx\n');
    expect(() => loadMarkdownTemplate(file)).toThrow(/outside its folder/);
    expect(loadMarkdownTemplate(file, {}, [path.dirname(folder)]).template).toBe(path.join(path.dirname(folder), 'elsewhere.docx'));
    fs.writeFileSync(file, '---\ntemplate: nope\n---\nx\n');
    expect(() => loadMarkdownTemplate(file)).toThrow(/names template "nope"/);
    fs.rmSync(folder, { recursive: true, force: true });
  });
});

describe('where a variable is and is not replaced (A23 self-review)', () => {
  const body = (source: string, given: Record<string, string> = { a: 'x_y', h: '# no', s: '    pad' }): string => {
    const md = readMarkdownTemplate(source, given).markdown;
    return md.slice(md.indexOf('\n---\n') + 5);
  };

  it.each([
    ['indented code', 'text\n\n    {{a}} indented\n'],
    ['a tilde fence in a quote', '> ~~~\n> {{a}}\n> ~~~\n'],
    ['a fence under a list item', '- item\n\n      ~~~\n      {{a}}\n      ~~~\n'],
    ['a formula, whose braces are LaTeX', '$$\ne^{{a}}\n$$\n'],
  ])('keeps %s as written', (_, source) => {
    expect(body(source)).toBe(source);
    expect(readMarkdownTemplate(source).unfilled).toEqual([]);
  });

  it.each([
    ['- {{h}}\n', '- \\# no\n'],
    ['> {{h}}\n', '> \\# no\n'],
    ['1. {{h}}\n', '1. \\# no\n'],
    ['{{s}}\n', 'pad\n'],
  ])('keeps a value that starts %j from starting a block', (source, expected) => {
    expect(body(source)).toBe(expected);
  });
});

describe('a value is the same text wherever it lands (A23 customer test)', () => {
  const VALUE = '$5 a_b *s* [x] ~t~ `c` <u> & &amp; | \\ #';
  const text = (xml: string): string[] =>
    [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')).filter((line) => line.trim() !== '');

  const compose = async (markdown: string, base = 'blank', given: Record<string, string> = { v: VALUE }) => {
    const read = readMarkdownTemplate(markdown, given);
    const parser = DocxParser.createNewDocument(base as never);
    const result = await composeDocument(parser, read.markdown, { templateVariables: read });
    expect(result.errors).toEqual([]);
    const zip = new AdmZip(parser.rezip());
    return { result, zip, body: zip.readAsText('word/document.xml') };
  };

  it('keeps every character in headings, tables, notes and citations', async () => {
    const { zip, body } = await compose('# H {{v}}\n\n| {{v}} | b |\n|---|---:|\n| c | {{v}} |\n\nn[^1] k[@k]\n\n[^1]: foot {{v}}\n\n[@k]: cite {{v}}\n');
    const lines = text(body);
    expect(lines.filter((l) => l === VALUE)).toHaveLength(2);
    expect(lines).toContain(`H ${VALUE}`);
    expect(lines).toContain(`[1] cite ${VALUE}`);
    expect(text(zip.readAsText('word/footnotes.xml'))).toContain(` foot ${VALUE}`);
  });

  it('keeps an amount with a backslash escape in a table cell', async () => {
    const { body } = await compose('| a | b |\n|---|---:|\n| c | \\$38,500 |\n| d | &amp; |\n', 'blank', {});
    expect(text(body)).toContain('$38,500');
    expect(text(body)).toContain('&');
  });

  it('reads the formatting of a footnote', async () => {
    const { zip } = await compose('n[^1]\n\n[^1]: a **bold** *it* `code` and [site](https://example.com/x)\n', 'blank', {});
    const notes = zip.readAsText('word/footnotes.xml');
    expect(text(notes)).toContain(' a bold it code and site');
    expect(notes).toMatch(/<w:b\/>/);
    expect(notes).toMatch(/<w:i\/>/);
    expect(notes).toMatch(/<w:hyperlink /);
    expect(zip.readAsText('word/_rels/footnotes.xml.rels')).toContain('https://example.com/x');
  });

  it('makes a variable without a value the same placeholder as the cover field of that name', async () => {
    const { result, body } = await compose('## S\n\nFor {{client}}.\n', 'report', {});
    expect(text(body)).toContain('For [Client or audience].');
    expect((result.placeholdersRemaining ?? []).map((p) => p.text)).not.toContain('[client]');
  });
});

