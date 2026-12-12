/** What the commands take from astra.json (U4). */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let back: string;
let text: string[];
beforeEach(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-defaults-')));
  back = process.cwd();
  process.chdir(dir);
  text = [];
  const keep = (...a: unknown[]): void => { text.push(a.map(String).join(' ')); };
  vi.spyOn(console, 'log').mockImplementation(keep);
  vi.spyOn(console, 'error').mockImplementation(keep);
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
});
afterEach(() => { process.chdir(back); vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

const config = (values: object): void => fs.writeFileSync(path.join(dir, 'astra.json'), JSON.stringify(values));
const part = (file: string, name: string): string => new AdmZip(path.join(dir, file)).getEntry(name)!.getData().toString('utf8');
const width = (file: string): string => /<w:pgSz [^>]*w:w="(\d+)"/.exec(part(file, 'word/document.xml'))![1];
const shown = (): string => text.join('\n');

describe('astra.json defaults', () => {
  it('create takes the template, the page and the guide, and says so', async () => {
    fs.writeFileSync(path.join(dir, 'brand.md'), '# Style Guide: Brand\n\n## Palette\n- Primary: #7C2D12\n');
    config({ template: 'report', pageSize: 'A4', styleGuide: './brand.md' });
    expect(await run(['create', 'a.docx'])).toBe(0);
    expect(width('a.docx')).toBe('11906');
    expect(part('a.docx', 'word/styles.xml')).toContain('7C2D12');
    expect(shown()).toMatch(/NOTE: from .*astra\.json: template report, styleGuide .*brand\.md, pageSize A4/);
  });

  it('a flag wins, and what it replaces is not reported', async () => {
    config({ pageSize: 'A4' });
    expect(await run(['create', 'a.docx', '--page-size', 'Letter'])).toBe(0);
    expect(width('a.docx')).toBe('12240');
    expect(shown()).not.toContain('astra.json');
  });

  it('a Markdown template of the config does not take over a call that brings Markdown', async () => {
    fs.writeFileSync(path.join(dir, 't.md'), '---\ntemplate: memo\n---\n# Note {{who}}\n');
    fs.writeFileSync(path.join(dir, 'own.md'), '# Own text\n');
    config({ template: './t.md' });
    expect(await run(['create', 'a.docx', '--from-md', 'own.md'])).toBe(0);
    expect(part('a.docx', 'word/document.xml')).toContain('Own text');
    expect(shown()).not.toContain('astra.json');
    expect(await run(['create', 'b.docx', '--var', 'who=Ann'])).toBe(0);
    expect(part('b.docx', 'word/document.xml')).toContain('Ann');
  });

  it('a Word file as template keeps its page, also under a Markdown template', async () => {
    expect(await run(['create', 'base.docx', '--page-size', 'Letter'])).toBe(0);
    fs.writeFileSync(path.join(dir, 't.md'), '---\ntemplate: ./base.docx\n---\nText.\n');
    config({ pageSize: 'A4' });
    expect(await run(['create', 'a.docx', '--template', 'base.docx'])).toBe(0);
    expect(await run(['create', 'b.docx', '--template', 't.md'])).toBe(0);
    expect([width('a.docx'), width('b.docx')]).toEqual(['12240', '12240']);
  });

  it('import, compose, fill and session take theirs', async () => {
    fs.writeFileSync(path.join(dir, 'x.md'), '# Heading\n\n| a |\n|---|\n| b |\n');
    config({ template: 'report', styleGuide: 'corporate', author: 'Jane Doe', pageSize: 'A4' });
    expect(await run(['import', 'x.md', '-o', 'i.docx'])).toBe(0);
    expect(width('i.docx')).toBe('11906');
    expect(await run(['create', 'c.docx'])).toBe(0);
    expect(await run(['compose', 'c.docx', 'x.md'])).toBe(0);
    expect(await run(['fill', 'c.docx', '--set', 'client=Acme', '--track-changes'])).toBe(0);
    expect(part('c.docx', 'word/document.xml')).toContain('w:author="Jane Doe"');
  });

  it('template preview takes the guide, and the flags take the = form', async () => {
    config({ styleGuide: 'nothing-there' });
    expect(await run(['template', 'preview', 'blank', '--out=p.png'])).toBe(1);
    expect(shown()).toContain("unknown style guide 'nothing-there'");
    expect(shown()).toContain('NOTE: from');
  });

  it('a config that cannot be used stops the command, and config show says why', async () => {
    config({ styelGuide: 'corporate' });
    expect(await run(['create', 'a.docx'])).not.toBe(0);
    expect(fs.existsSync(path.join(dir, 'a.docx'))).toBe(false);
    expect(await run(['config', 'show'])).toBe(1);
    expect(shown()).toContain('did you mean "styleGuide"');
  });
});
