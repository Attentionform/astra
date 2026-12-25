/** `batch --matrix` fills `{{column}}` in the document itself, not only in the operations and the output name. */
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
const text = (docx: string, part = 'word/document.xml') =>
  [...new AdmZip(docx).readAsText(part).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')).join('\n');
const errors = () => vi.mocked(console.error).mock.calls.join('\n');

beforeAll(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-matrix-')));
  vi.spyOn(console, 'log').mockImplementation(() => {});
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterAll(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('batch --matrix on a letter', () => {
  it('writes one filled letter a row, with no operations file', async () => {
    const letter = await made('letter', '# For {{client}}\n\nDear {{ client }}, you owe {{sum}}. `{{client}}` is the field.\n\n| name |\n|---|\n| {{client}} |\n\nNote[^a].\n\n[^a]: About {{client}}.\n');
    const csv = write('v.csv', 'client,sum\nAcme & <Sons>,"12\n13"\nBo,{{client}}\n');
    expect(await run(['batch', letter, '--matrix', csv, '--out', at('out-{{sum}}-{{client}}.docx').replace('-{{sum}}', '')]), errors()).toBe(0);
    const acme = at('out-Acme & <Sons>.docx');
    expect(text(acme)).toContain('For Acme &amp; &lt;Sons&gt;');
    expect(text(acme)).toContain('Dear Acme &amp; &lt;Sons&gt;, you owe 1213. {{client}} is the field.');
    expect(new AdmZip(acme).readAsText('word/document.xml')).toContain('<w:br/>');
    expect(text(acme, 'word/footnotes.xml')).toContain('About Acme');
    // A value is written as it is: what it holds is not filled again.
    expect(text(at('out-Bo.docx'))).toContain('Dear Bo, you owe {{client}}.');
    expect(text(letter)).toContain('{{sum}}');
  });

  it('fills a placeholder that Word split over runs, and keeps the form of its first letter', async () => {
    const base = await made('split', 'x\n');
    const zip = new AdmZip(base);
    const xml = zip.readAsText('word/document.xml').replace(/<w:body>/, '<w:body><w:p><w:r><w:t xml:space="preserve">Hi {</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>{cli</w:t></w:r><w:r><w:t>ent}} now</w:t></w:r></w:p>');
    zip.updateFile('word/document.xml', Buffer.from(xml));
    zip.writeZip(base);
    expect(await run(['batch', base, '--matrix', write('one.csv', 'client\nAcme\n'), '--out', at('split-{{client}}.docx')]), errors()).toBe(0);
    expect(text(at('split-Acme.docx'))).toContain('Hi Acme now');
  });

  it('fills paragraphs whose style name only happens to hold "code", and one that holds a box of code', async () => {
    const base = await made('names', 'x\n');
    const zip = new AdmZip(base);
    const styled = (style: string, text: string) => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const box = `<w:p><w:r><w:t>Hello {{client}}</w:t></w:r><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="s"><v:textbox><w:txbxContent>${styled('Code', '{{client}}')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body>${styled('PostalCode', 'Zip {{client}}')}${box}`)));
    zip.writeZip(base);
    expect(await run(['batch', base, '--matrix', write('three.csv', 'client\nAcme\n'), '--out', at('names-{{client}}.docx')]), errors()).toBe(0);
    const out = new AdmZip(at('names-Acme.docx')).readAsText('word/document.xml');
    expect(out).toContain('Zip Acme');
    expect(out).toContain('Hello Acme');
    expect(out).toContain('{{client}}');
  });

  it('judges a run as code by its font', async () => {
    const base = await made('fonts', 'x\n');
    const zip = new AdmZip(base);
    const font = (attributes: string) => `<w:p><w:r><w:rPr><w:rFonts ${attributes}/></w:rPr><w:t>{{client}}</w:t></w:r></w:p>`;
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body>${font('w:hAnsi="Courier New"')}${font('w:ascii="Hack"')}${font('w:ascii="Monotype Corsiva"')}`)));
    zip.writeZip(base);
    expect(await run(['batch', base, '--matrix', write('four.csv', 'client\nAcme\n'), '--out', at('fonts-{{client}}.docx')]), errors()).toBe(0);
    const out = new AdmZip(at('fonts-Acme.docx')).readAsText('word/document.xml');
    expect(out.match(/\{\{client\}\}/g)).toHaveLength(2);
    expect(out).toContain('>Acme<');
  });

  it('writes nothing when the document asks for a column the file does not have', async () => {
    const letter = await made('typo', 'Dear {{clinet}}.\n');
    vi.mocked(console.error).mockClear();
    expect(await run(['batch', letter, '--matrix', write('two.csv', 'client\nAcme\n'), '--out', at('typo-{{client}}.docx')])).toBe(1);
    expect(errors()).toContain('{{clinet}}');
    expect(fs.existsSync(at('typo-Acme.docx'))).toBe(false);
  });
});
