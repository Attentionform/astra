/** `astra template list | preview` (A25). */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { TEMPLATE_NAMES, hasExportPdfBackend, listTemplates, previewTemplate } from '@attentionform/astra-engine';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let text: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-template-'));
  text = [];
  const keep = (...a: unknown[]): void => { text.push(a.map(String).join(' ')); };
  vi.spyOn(console, 'log').mockImplementation(keep);
  vi.spyOn(console, 'error').mockImplementation(keep);
  vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((chunk: unknown) => { keep(chunk); return true; });
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

const canRender = await hasExportPdfBackend();

describe('listTemplates', () => {
  it('has every built-in, and every field it names can be filled on a new document', async () => {
    const templates = await listTemplates();
    expect(templates.map((t) => t.name)).toEqual([...TEMPLATE_NAMES]);
    for (const template of templates) {
      if (template.fields.length === 0) continue;
      for (const field of template.fields) expect(field, template.name).not.toMatch(/[.]$|^(say|state|describe|what|how) /);
      const file = path.join(dir, `${template.name}.docx`);
      expect(await run(['create', file, '--template', template.name])).toBe(0);
      const sets = template.fields.flatMap((slot) => ['--set', `${slot}=Value`]);
      expect(await run(['fill', file, ...sets, '--all']), `${template.name}: ${template.fields.join(', ')}\n${text.join('\n')}`).toBe(0);
    }
  });
});

describe('astra template', () => {
  it('lists', async () => {
    expect(await run(['template', 'list'])).toBe(0);
    for (const name of TEMPLATE_NAMES) expect(text.join('\n')).toContain(name);
  });

  it('refuses a name that is not there, a destination that is not a PNG and a missing --out', async () => {
    expect(await run(['template', 'preview', 'reprot', '--out', path.join(dir, 'p.png')])).toBe(2);
    expect(text.join('\n')).toContain('did you mean "report"');
    expect(await run(['template', 'preview', 'report', '--out', path.join(dir, 'p.jpg')])).toBe(2);
    expect(await run(['template', 'preview', 'report'])).toBe(2);
    expect(fs.readdirSync(dir)).toEqual([]);
    await expect(previewTemplate('nope')).rejects.toThrow(/no built-in template/);
  });

  it.skipIf(!canRender)('renders a page, keeps an existing file without --force, and takes a guide', async () => {
    const file = path.join(dir, 'page.png');
    expect(await run(['template', 'preview', 'blank', '--style-guide', 'corporate', '--out', file])).toBe(0);
    const first = fs.readFileSync(file);
    expect(first.subarray(1, 4).toString()).toBe('PNG');
    expect(await run(['template', 'preview', 'blank', '--out', file])).toBe(2);
    expect(await run(['template', 'preview', 'blank', '--out', file, '--force'])).toBe(0);
    expect(fs.readFileSync(file).equals(first)).toBe(false);
  }, 180_000);
});
