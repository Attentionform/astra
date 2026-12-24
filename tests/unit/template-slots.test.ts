/** Every sample line of a template is a place that `fill` lists: what stays unfilled is seen in brackets, not sent as if written. */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';

let dir: string;
const at = (name: string) => path.join(dir, name);
const said = () => vi.mocked(console.log).mock.calls.join('\n');
const paragraphs = (docx: string) =>
  [...new AdmZip(docx).readAsText('word/document.xml').matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''));

beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-slots-')));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

const SLOTS = {
  newsletter: { lead_headline: 'Lead story headline', second_headline: 'Second story headline', third_headline: 'Third story headline', pull_quote: 'A pull quote or key fact for the sidebar.' },
  report: { finding_one: 'Finding one', table_title: 'Table title', key_point: 'Key point the reader must not miss.' },
};

describe.each(Object.entries(SLOTS))('the %s template', (name, slots) => {
  it('lists its sample lines, and fills them by name', async () => {
    expect(await run(['create', at(`${name}.docx`), '--template', name, '--force'])).toBe(0);
    for (const words of Object.values(slots)) expect(paragraphs(at(`${name}.docx`)).join('\n')).toContain(`[${words}]`);
    vi.mocked(console.log).mockClear();
    expect(await run(['fill', at(`${name}.docx`)])).toBe(0);
    for (const slot of Object.keys(slots)) expect(said()).toContain(`${slot}=`);
    const sets = Object.keys(slots).flatMap((slot) => ['--set', `${slot}=Filled ${slot}`]);
    expect(await run(['fill', at(`${name}.docx`), ...sets]), vi.mocked(console.error).mock.calls.join('\n')).toBe(0);
    const text = paragraphs(at(`${name}.docx`));
    for (const [slot, words] of Object.entries(slots)) {
      expect(text.join('\n')).toContain(`Filled ${slot}`);
      expect(text.join('\n')).not.toContain(`[${words}]`);
    }
    if (name === 'report') {
      expect(text.join('\n')).toContain('Table 1. Filled table_title');
      // The contents page names the heading as it now reads.
      expect(text.filter((line) => line.startsWith('Filled finding_one'))).toHaveLength(2);
      expect(text.join('\n')).not.toContain('Finding one');
    }
  });
});

it('a tracked fill of a heading tracks its contents entry too', async () => {
  expect(await run(['create', at('tracked.docx'), '--template', 'report', '--force'])).toBe(0);
  expect(await run(['fill', at('tracked.docx'), '--set', 'finding_one=Tracked heading', '--track-changes'])).toBe(0);
  const xml = new AdmZip(at('tracked.docx')).readAsText('word/document.xml');
  expect([...xml.matchAll(/<w:delText[^>]*>\[Finding one\]</g)]).toHaveLength(2);
});

it('leaves a contents line that names the heading twice, and fills the heading', async () => {
  expect(await run(['create', at('twice.docx'), '--template', 'report', '--force'])).toBe(0);
  const zip = new AdmZip(at('twice.docx'));
  const xml = zip.readAsText('word/document.xml');
  const target = /<w:hyperlink w:anchor="[^"]+" w:history="1">(?:(?!<\/w:hyperlink>)[\s\S])*?\[Finding one\]/.exec(xml)![0];
  const extra = '<w:hyperlink w:anchor="_Toc99999999_9"><w:r><w:t>Overview of [Finding one] </w:t></w:r></w:hyperlink>';
  zip.updateFile('word/document.xml', Buffer.from(xml.replace(target, `${extra}${target}`)));
  zip.writeZip(at('twice.docx'));
  expect(await run(['fill', at('twice.docx'), '--set', 'finding_one=Alpha']), vi.mocked(console.error).mock.calls.join('\n')).toBe(0);
  expect(paragraphs(at('twice.docx')).join('\n')).toContain('Alpha');
});
