/** Faults in Markdown, HTML and file handling that a first-use test found, older than this release. */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';

let dir: string;
const at = (name: string) => path.join(dir, name);
const write = (name: string, text: string) => (fs.writeFileSync(at(name), text), at(name));
const made = async (name: string, markdown: string) => {
  expect(await run(['import', write(`${name}.md`, markdown), '-o', at(`${name}.docx`), '--force']), markdown).toBe(0);
  return at(`${name}.docx`);
};
const exported = async (docx: string, format: 'markdown' | 'html') => {
  const out = `${docx}.${format}`;
  expect(await run(['export', docx, '--format', format, '-o', out, '--force'])).toBe(0);
  return fs.readFileSync(out, 'utf8');
};
const documentText = (docx: string) => [...new AdmZip(docx).readAsText('word/document.xml').matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');

beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-older-')));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('Markdown that ASTra reads', () => {
  it('takes tags written as code, and links written in angle brackets', async () => {
    const docx = await made('code', '# Using `Vec<T>`\n\na `<div>` b and `![x](y)` here\n\n- item `<p>`\n\n| c |\n|---|\n| `<br/><i>` |\n\nsee <https://example.com/a> or [b](<https://example.com/(x)>)\n');
    expect(documentText(docx)).toContain('&lt;div&gt;');
    const again = await exported(docx, 'markdown');
    await made('again', again);
  });

  it('keeps an entity written as text through a round trip', async () => {
    const first = await made('entity', 'Write &amp;lt; and &amp;amp; here.\n');
    const second = await made('entity2', await exported(first, 'markdown'));
    expect(documentText(second)).toBe(documentText(first));
  });

  it('finds a picture whose path is written with %20', async () => {
    fs.writeFileSync(at('a b.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'));
    await made('pic', '![p](a%20b.png)\n');
  });

  it('takes an SVG that names its public document type, and stores it without', async () => {
    write('i.svg', '<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd"><svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"><rect width="9" height="9"/></svg>');
    const docx = await made('svg', '![i](i.svg)\n');
    const zip = new AdmZip(docx);
    const svg = zip.getEntries().find((e) => e.entryName.endsWith('.svg'))!;
    expect(svg.getData().toString('utf8')).not.toContain('DOCTYPE');
    write('bad.svg', '<!DOCTYPE svg [<!ENTITY a "b">]><svg xmlns="http://www.w3.org/2000/svg"/>');
    expect(await run(['import', write('bad.md', '![i](bad.svg)\n'), '-o', at('bad.docx')])).not.toBe(0);
  });
});

describe('exports', () => {
  it('write a numbered list of a style as a list', async () => {
    expect(await run(['create', at('r.docx'), '--template', 'report', '--force'])).toBe(0);
    const zip = new AdmZip(at('r.docx'));
    expect(zip.readAsText('word/document.xml')).toContain('ListNumber');
    expect(await exported(at('r.docx'), 'markdown')).toMatch(/^1\. /m);
    expect(await exported(at('r.docx'), 'html')).toContain('<ol');
  });

  it('give every contents link in HTML a place to go', async () => {
    const html = await exported(at('r.docx'), 'html');
    const targets = [...html.matchAll(/href="#([^"]+)"/g)].map((m) => m[1]);
    expect(targets.length).toBeGreaterThan(0);
    for (const target of targets) expect(html, target).toContain(`id="${target}"`);
  });
});

describe('a new report', () => {
  it('has a bookmark for every contents entry, and no warning about them', async () => {
    const log = vi.mocked(console.log);
    log.mockClear();
    vi.mocked(console.error).mockClear();
    expect(await run(['create', at('n.docx'), '--template', 'report', '--force'])).toBe(0);
    const xml = new AdmZip(at('n.docx')).readAsText('word/document.xml');
    const links = [...xml.matchAll(/w:anchor="(_Toc[^"]+)"/g)].map((m) => m[1]);
    expect(links.length).toBeGreaterThan(0);
    for (const link of links) expect(xml, link).toContain(`w:name="${link}"`);
    expect([...log.mock.calls, ...vi.mocked(console.error).mock.calls].join('\n')).not.toContain('not verified');
  });
});

describe.skipIf(process.platform === 'win32')('a file reached through a link', () => {
  it('is edited where it is, and the link stays a link', async () => {
    const real = await made('real', 'One.\n');
    fs.symlinkSync(real, at('link.docx'));
    expect(await run(['append', at('link.docx'), 'Two.'])).toBe(0);
    expect(fs.lstatSync(at('link.docx')).isSymbolicLink()).toBe(true);
    expect(documentText(real)).toContain('Two.');
  });
});
