/**
 * The command line and the folder jail (UX-17): a file that a person names in a flag is allowed, and the files that a Markdown file references are allowed in
 * its own folder and in --allowed-dir. The test folder is not the working directory, so every path here is outside the old default jail.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWmjnQAAAABJRU5ErkJggg==', 'base64');
const GUIDE = ['# Style Guide: Brand', '', '## Typography', '- Font Family: Georgia', ''].join('\n');

let dir: string;
let errors: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-named-'));
  for (const sub of ['docs', 'brand', 'assets', 'elsewhere']) fs.mkdirSync(path.join(dir, sub));
  fs.writeFileSync(path.join(dir, 'brand', 'brand.md'), GUIDE);
  fs.writeFileSync(path.join(dir, 'docs', 'near.png'), PNG);
  fs.writeFileSync(path.join(dir, 'assets', 'logo.png'), PNG);
  fs.writeFileSync(path.join(dir, 'elsewhere', 'secret.png'), PNG);
  errors = [];
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation((...a: unknown[]) => { errors.push(a.join(' ')); });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { errors.push(String(chunk)); return true; });
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

const at = (...parts: string[]): string => path.join(dir, ...parts);
const media = (file: string): number => new AdmZip(file).getEntries().filter((e) => e.entryName.startsWith('word/media/')).length;
const styles = (file: string): string => new AdmZip(file).getEntry('word/styles.xml')!.getData().toString('utf8');
const md = (name: string, body: string): string => { fs.writeFileSync(at('docs', name), body); return at('docs', name); };
const ok = async (args: string[]): Promise<void> => { errors.length = 0; expect(await run(args), errors.join('\n')).toBe(0); };

describe('a style guide named on the command line', () => {
  it('is read wherever it is, by create, import, compose, batch and validate', async () => {
    const guide = at('brand', 'brand.md');
    const text = md('a.md', '# A\n\nBody.\n');
    await ok(['create', at('docs', 'c.docx'), '--style-guide', guide]);
    expect(styles(at('docs', 'c.docx'))).toContain('Georgia');
    await ok(['import', text, '-o', at('docs', 'i.docx'), '--style-guide', guide]);
    await ok(['compose', at('docs', 'c.docx'), text, '--style-guide', guide]);
    fs.writeFileSync(at('docs', 'ops.json'), JSON.stringify({ operations: [{ action: 'insert', anchor: 'end', type: 'paragraph', text: 'More.' }] }));
    await ok(['batch', at('docs', 'c.docx'), at('docs', 'ops.json'), '--style-guide', guide]);
    await ok(['validate', at('docs', 'c.docx'), '--style-guide', guide]);
  });

  it('a relative name is read from the working folder, else from --allowed-dir, and a missing one is still refused', async () => {
    await ok(['create', at('docs', 'r.docx'), '--allowed-dir', at('brand'), '--style-guide', 'brand.md']);
    errors.length = 0;
    expect(await run(['create', at('docs', 'm.docx'), '--style-guide', at('brand', 'missing.md')])).not.toBe(0);
    expect(errors.join('\n')).toMatch(/not found/);
  });
});

describe('files that a Markdown file references', () => {
  it('are read from its own folder, for create --from-md, import and compose', async () => {
    const text = md('img.md', '# A\n\n![near](near.png)\n');
    await ok(['create', at('docs', 'c.docx'), '--from-md', text]);
    expect(media(at('docs', 'c.docx'))).toBe(1);
    await ok(['import', text, '-o', at('docs', 'i.docx')]);
    expect(media(at('docs', 'i.docx'))).toBe(1);
    await ok(['create', at('docs', 'b.docx')]);
    await ok(['compose', at('docs', 'b.docx'), text]);
    expect(media(at('docs', 'b.docx'))).toBe(1);
  });

  it('are also read from --allowed-dir', async () => {
    const text = md('both.md', '# A\n\n![near](near.png)\n\n![logo](logo.png)\n');
    await ok(['create', at('docs', 'c.docx'), '--from-md', text, '--allowed-dir', at('assets')]);
    expect(media(at('docs', 'c.docx'))).toBeGreaterThanOrEqual(1);
    await ok(['create', at('docs', 'd.docx'), '--from-md', md('abs.md', `![logo](${at('assets', 'logo.png').replace(/\\/g, '/')})\n`), '--allowed-dir', at('assets')]);
  });

  it('are refused outside both folders, and nothing is written', async () => {
    const text = md('out.md', '![x](../elsewhere/secret.png)\n');
    errors.length = 0;
    expect(await run(['create', at('docs', 'no.docx'), '--from-md', text, '--allowed-dir', at('assets')])).not.toBe(0);
    expect(errors.join('\n')).toMatch(/outside the allowed directory/);
    expect(fs.existsSync(at('docs', 'no.docx'))).toBe(false);
  });
});
