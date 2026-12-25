/** `batch --matrix`: faults found by a review of the release candidate. */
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
  expect(await run(['import', write(`${name}.md`, markdown), '-o', at(`${name}.docx`), '--force'])).toBe(0);
  return at(`${name}.docx`);
};
/** A file as other programs write it: no paragraph ids. */
const withoutIds = (docx: string) => {
  const zip = new AdmZip(docx);
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/ w14:(?:paraId|textId)="[^"]*"/g, '')));
  zip.writeZip(docx);
  return docx;
};
const text = (docx: string) =>
  [...new AdmZip(docx).readAsText('word/document.xml').matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)]
    .map((p) => [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''))
    .join('\n')
    .replace(/&quot;/g, '"');
const said = () => [...vi.mocked(console.log).mock.calls, ...vi.mocked(console.error).mock.calls].join('\n');
const merge = (template: string, csv: string, out: string, ...more: string[]) => run(['batch', template, '--matrix', csv, '--out', at(out), ...more]);

beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-matrix-faults-')));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('batch --matrix', () => {
  it('reads a quote inside a value as a character and never joins two rows', async () => {
    const letter = await made('inch', 'For {{client}}: {{size}} in {{city}}.\n');
    const csv = write('inch.csv', 'client,size,city\nAcme,24" monitor,Oslo\nBolt,27" monitor,Rome\nCrate,32,Bonn\n');
    expect(await merge(letter, csv, 'inch-{{client}}.docx'), said()).toBe(0);
    expect(text(at('inch-Acme.docx'))).toContain('For Acme: 24" monitor in Oslo.');
    expect(text(at('inch-Bolt.docx'))).toContain('For Bolt: 27" monitor in Rome.');
    expect(text(at('inch-Crate.docx'))).toContain('For Crate: 32 in Bonn.');
  });

  it('refuses text after the closing quote of a value, and names the row', async () => {
    const letter = await made('after', 'For {{client}}: {{size}}.\n');
    const csv = write('after.csv', 'client,size\nAcme,"24" monitor\n');
    expect(await merge(letter, csv, 'after-{{client}}.docx')).not.toBe(0);
    expect(said()).toContain('line 2');
    expect(fs.existsSync(at('after-Acme.docx'))).toBe(false);
  });

  it('makes no letter for an empty row, such as a spreadsheet leaves at the end', async () => {
    const letter = await made('blank', 'For {{client}}.\n');
    const csv = write('blank.csv', 'client,size\nAcme,1\n,\n,\n');
    expect(await merge(letter, csv, 'blank-{{client}}.docx'), said()).toBe(0);
    expect(fs.readdirSync(dir).filter((n) => n.startsWith('blank-'))).toEqual(['blank-Acme.docx']);
  });

  it('says that a file uses semicolons', async () => {
    const letter = await made('semi', 'For {{client}}.\n');
    expect(await merge(letter, write('semi.csv', 'client;total\nAcme;5\n'), 'semi-{{client}}.docx')).not.toBe(0);
    expect(said()).toContain('semicolons');
  });

  it('refuses a value that a Word file cannot hold', async () => {
    const letter = await made('bad', 'For {{client}}.\n');
    expect(await merge(letter, write('bad.csv', 'client\nA\uFFFEB\n'), 'bad-{{client}}.docx')).not.toBe(0);
    expect(said()).toContain('line 2');
  });

  it('keeps a value from naming a folder in --out, and says what it changed', async () => {
    const letter = await made('slash', 'For {{client}}.\n');
    fs.mkdirSync(at('slash'));
    const csv = write('slash.csv', 'client\nNovo A/S\n../escaped\n..\n');
    expect(await merge(letter, csv, 'slash/l-{{client}}.docx'), said()).toBe(0);
    expect(fs.readdirSync(at('slash')).sort()).toEqual(['l-..-escaped.docx', 'l-Novo A-S.docx', 'l--.docx'].sort());
    expect(fs.existsSync(at('escaped.docx'))).toBe(false);
    expect(said()).toContain('file name');
    expect(text(at('slash/l-Novo A-S.docx'))).toContain('For Novo A/S.');
  });

  it('backs up the file as it was, not a filled copy', async () => {
    const letter = await made('keep', 'For {{client}}.\n');
    const before = fs.readFileSync(letter);
    expect(await merge(letter, write('keep.csv', 'client\nAcme\nBolt\n'), 'keep-{{client}}.docx', '--backup'), said()).toBe(0);
    const backup = fs.readdirSync(dir).find((n) => n.startsWith('keep') && n.includes('bak'));
    expect(backup, said()).toBeDefined();
    expect(fs.readFileSync(at(backup!)).equals(before)).toBe(true);
  });

  it('keeps the id that inspect gives for a paragraph with a placeholder', async () => {
    const letter = withoutIds(await made('ids', 'Dear {{client}},\n\nKind regards\n'));
    vi.mocked(console.log).mockClear();
    expect(await run(['inspect', letter, '--fidelity', 'compact', '--json'])).toBe(0);
    const id = /([0-9A-F]{8}) \| 1 \|/.exec(vi.mocked(console.log).mock.calls.join('\n'))![1]!;
    const ops = write('ids.json', JSON.stringify([{ action: 'insert', type: 'paragraph', anchor: id, position: 'after', text: 'Offer for {{client}}' }]));
    expect(await run(['batch', letter, ops, '--matrix', write('ids.csv', 'client\nAcme\n'), '--out', at('ids-{{client}}.docx')]), said()).toBe(0);
    expect(text(at('ids-Acme.docx'))).toContain('Dear Acme,\nOffer for Acme');
  });
});

describe('batch --stream', () => {
  it('keeps the document when a line that clears it fails', async () => {
    const doc = await made('stream', 'PRECIOUS\n');
    const bad = JSON.stringify([{ action: 'clearDoc' }, { action: 'replace', target: 'FFFFFFF0', find: 'x', text: 'y' }]);
    const good = JSON.stringify([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'ADDED' }]);
    const lines = write('lines.ndjson', `${bad}\n${good}\n`);
    const { Readable } = await import('stream');
    const input = vi.spyOn(process, 'stdin', 'get').mockReturnValue(Readable.from(fs.readFileSync(lines)) as never);
    try {
      await run(['batch', doc, '-', '--stream', '--on-error', 'continue']);
    } finally {
      input.mockRestore();
    }
    expect(text(doc), said()).toContain('PRECIOUS');
    expect(text(doc)).toContain('ADDED');
  });
});
