/** A style guide's header fill is for header rows: a table without one, such as the layout table of a cover, stays as drawn. */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';

let dir: string;
const at = (name: string) => path.join(dir, name);
const write = (name: string, text: string) => (fs.writeFileSync(at(name), text), at(name));
const said = () => [...vi.mocked(console.log).mock.calls, ...vi.mocked(console.error).mock.calls].join('\n');
const apply = async (name: string, ops: unknown[]) => {
  expect(await run(['import', write(`${name}.md`, 'Text\n'), '-o', at(`${name}.docx`), '--force'])).toBe(0);
  const guide = write('guide.md', '## Tables\n\n- Header Fill: #1F3864\n- Alternating Fill: #F1F2F3\n');
  expect(await run(['batch', at(`${name}.docx`), write(`${name}.json`, JSON.stringify(ops)), '--style-guide', guide]), said()).toBe(0);
  return new AdmZip(at(`${name}.docx`)).readAsText('word/document.xml');
};

beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-header-fill-')));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('a style guide with table fills', () => {
  it.each(['report', 'proposal'])('leaves the %s cover as drawn', async (template) => {
    const xml = await apply(`cover-${template}`, [{ action: 'coverPage', template, title: 'Launch Brief', subtitle: 'A plan' }]);
    expect(xml).not.toContain('w:fill="1F3864"');
    expect(xml).not.toContain('w:fill="F1F2F3"');
  });

  it('fills the header row of a table that has one, and no row of a table that has none', async () => {
    const rows = [['a', '1'], ['b', '2'], ['c', '3']];
    expect(await apply('with', [{ action: 'insert', type: 'table', anchor: 'end', headers: ['Name', 'Value'], rows }])).toContain('w:fill="1F3864"');
    expect(await apply('without', [{ action: 'insert', type: 'table', anchor: 'end', rows }])).not.toContain('w:fill="1F3864"');
  });
});
