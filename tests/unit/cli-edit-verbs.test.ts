/** Editing from the command line without writing JSON (UX-19): `astra replace`, `astra append` and `astra fill`, on the batch engine. */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument } from '@attentionform/astra-engine';
import { listPlaceholders } from '../../packages/engine/src/placeholders';
import { searchDocument } from '../../packages/engine/src/search';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let out: string[];
let err: string[];
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-verbs-'));
  out = [];
  err = [];
  vi.spyOn(console, 'log').mockImplementation((...a: unknown[]) => { out.push(a.join(' ')); });
  vi.spyOn(console, 'error').mockImplementation((...a: unknown[]) => { err.push(a.join(' ')); });
  vi.spyOn(process.stdout, 'write').mockImplementation((c: unknown) => { out.push(String(c)); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((c: unknown) => { err.push(String(c)); return true; });
});
afterEach(() => { vi.restoreAllMocks(); fs.rmSync(dir, { recursive: true, force: true }); });

const MD = '# Plan\n\nAcme ships in **May** with Acme staff.\n\n## Risks\n\nOne risk.\n\n## Budget\n\n| Item | Owner |\n| --- | --- |\n| Server | Acme |\n';
async function make(name = 'a.docx'): Promise<string> {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, MD);
  const file = path.join(dir, name);
  fs.writeFileSync(file, parser.rezip());
  return file;
}
const load = async (file: string) => {
  const parser = new DocxParser(fs.readFileSync(file));
  return { parser, ast: await parser.getAST() };
};
const texts = async (file: string): Promise<string[]> => {
  const { parser, ast } = await load(file);
  return (await searchDocument(parser, ast, '.', { regex: true, limit: 500 })).matches.map((h) => h.preview);
};
const all = () => [...out, ...err].join('\n');

describe('astra replace', () => {
  it('replaces the one match and keeps its formatting', async () => {
    const file = await make();
    expect(await run(['replace', file, 'May', 'June'])).toBe(0);
    expect(out.join('\n')).toMatch(/REPLACE OK/);
    const xml = new DocxParser(fs.readFileSync(file)).readDocumentXml();
    expect(xml).toMatch(/<w:b\/>(?:(?!<\/w:r>).)*June/s);
  });

  it('refuses several matches and lists them, and --all replaces every one, table cells included', async () => {
    const file = await make();
    const before = fs.readFileSync(file);
    expect(await run(['replace', file, 'Acme', 'Globex'])).not.toBe(0);
    expect(all()).toMatch(/3 matches/);
    expect(all()).toMatch(/--all/);
    expect(all()).toMatch(/r2c2/);
    expect(fs.readFileSync(file).equals(before)).toBe(true);
    expect(await run(['replace', file, 'Acme', 'Globex', '--all'])).toBe(0);
    expect((await texts(file)).join(' ')).not.toContain('Acme');
    expect((await texts(file)).join(' ').match(/Globex/g)).toHaveLength(3);
    const lines = err.filter((line) => /Replaced \d+ occurrences? of /.test(line));
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatch(/Replaced 3 occurrences of 'Acme'/);
    // What was done is not a warning.
    expect(lines[0]).not.toContain('WARNING');
  });

  it('says so when the text is not there', async () => {
    const file = await make();
    expect(await run(['replace', file, 'Zebra', 'x'])).not.toBe(0);
    expect(all()).toMatch(/not found/);
  });

  it('writes nothing with --dry-run, and marks a tracked change with --track-changes', async () => {
    const file = await make();
    const before = fs.readFileSync(file);
    expect(await run(['replace', file, 'May', 'June', '--dry-run'])).toBe(0);
    expect(fs.readFileSync(file).equals(before)).toBe(true);
    expect(await run(['replace', file, 'May', 'June', '--track-changes'])).toBe(0);
    const xml = new DocxParser(fs.readFileSync(file)).readDocumentXml();
    expect(xml).toContain('<w:ins ');
    expect(xml).toContain('<w:del ');
  });

  it('writes to --out and leaves the file as it was', async () => {
    const file = await make();
    const before = fs.readFileSync(file);
    const target = path.join(dir, 'b.docx');
    expect(await run(['replace', file, 'May', 'June', '--out', target])).toBe(0);
    expect(fs.readFileSync(file).equals(before)).toBe(true);
    expect((await texts(target)).join(' ')).toContain('June');
  });
});

describe('tables inside tables', () => {
  /** A table whose one cell holds a paragraph and a second table; both say "word", and the inner one holds a form field. */
  function nested(): string {
    const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
    const tbl = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
    const field = '<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:t>Inner name</w:t></w:r></w:sdtContent></w:sdt>';
    const body = tbl(`<w:p><w:r><w:t>outer word</w:t></w:r></w:p>${tbl(`<w:p><w:r><w:t>inner word </w:t></w:r>${field}</w:p>`)}<w:p/>`);
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`)));
    const file = path.join(dir, 'n.docx');
    fs.writeFileSync(file, zip.toBuffer());
    return file;
  }

  it('counts and replaces the words of a text box too, once for both copies of it', async () => {
    const file = nested();
    const zip = new AdmZip(file);
    const box = (word: string) => `<w:txbxContent><w:p><w:r><w:t>${word} boxed</w:t></w:r></w:p></w:txbxContent>`;
    const vml = `<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="b" style="width:100pt;height:20pt"><v:textbox>${box('word')}</v:textbox></v:shape></w:pict>`;
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('>outer word</w:t></w:r>', `>outer word</w:t></w:r><w:r>${vml}</w:r>`)));
    fs.writeFileSync(file, zip.toBuffer());
    expect(await run(['replace', file, 'word', 'term'])).not.toBe(0);
    expect(await run(['replace', file, 'word', 'term', '--all'])).toBe(0);
    const words = [...new DocxParser(fs.readFileSync(file)).readDocumentXml().matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('|');
    expect(words).not.toMatch(/\bword\b/);
    expect(words).toContain('term boxed');
  });

  it('replaces in a table inside a table too', async () => {
    const file = nested();
    expect(await run(['replace', file, 'word', 'term', '--all'])).toBe(0);
    const words = [...new DocxParser(fs.readFileSync(file)).readDocumentXml().matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('');
    expect(words).toContain('outer term');
    expect(words).toContain('inner term');
  });

  it('offers and fills a field in a table inside a table', async () => {
    const file = nested();
    expect(await run(['fill', file])).toBe(0);
    expect(out.join('\n')).toMatch(/--set "Inner name=…"/i);
    expect(await run(['fill', file, '--set', 'inner name=Ada'])).toBe(0);
    expect(new DocxParser(fs.readFileSync(file)).readDocumentXml()).toContain('Ada');
  });
});

describe('astra append', () => {
  const order = async (file: string) => (await load(file)).ast.sections.flatMap((s) => s.nodes).map((n) => n.metadata.text);

  it('adds a paragraph at the end', async () => {
    const file = await make();
    expect(await run(['append', file, 'The end.'])).toBe(0);
    expect((await order(file)).at(-1)).toBe('The end.');
  });

  it('adds at the end of the section of a heading with --after', async () => {
    const file = await make();
    expect(await run(['append', file, 'Second risk.', '--after', 'risks'])).toBe(0);
    const lines = await order(file);
    expect(lines.indexOf('Second risk.')).toBe(lines.indexOf('One risk.') + 1);
    expect(await run(['append', file, 'Intro note.', '--after', 'Plan'])).toBe(0);
    expect((await order(file)).at(-1)).toBe('Intro note.');
  });

  it('adds before the empty paragraphs that close a section, not after them', async () => {
    const file = await make();
    expect(await run(['append', file, '', '--after', 'Risks'])).toBe(0);
    expect(await run(['append', file, 'Second risk.', '--after', 'Risks'])).toBe(0);
    const lines = await order(file);
    expect(lines.indexOf('Second risk.')).toBe(lines.indexOf('One risk.') + 1);
    expect(lines[lines.indexOf('Second risk.') + 1]).toBe('');
  });

  it('writes in the body style of the section, so the added text looks like the rest', async () => {
    const file = path.join(dir, 'p.docx');
    fs.writeFileSync(file, DocxParser.createNewDocument('proposal').rezip());
    expect(await run(['append', file, 'Prices hold.', '--after', 'Terms'])).toBe(0);
    const xml = new DocxParser(fs.readFileSync(file)).readDocumentXml();
    const added = xml.split('</w:p>').find((p) => p.includes('Prices hold.'))!;
    expect(added).toContain('<w:pStyle w:val="BodyText"/>');
  });

  it('names the headings when there is no such heading', async () => {
    const file = await make();
    expect(await run(['append', file, 'x', '--after', 'Summary'])).not.toBe(0);
    expect(all()).toContain('Risks');
    expect(all()).toContain('Budget');
  });
});

describe('astra fill', () => {
  const report = (): string => {
    const file = path.join(dir, 'r.docx');
    fs.writeFileSync(file, DocxParser.createNewDocument('report').rezip());
    return file;
  };
  /** A document whose three cells ask for the same label and have no name of their own, as a table of a user's own would. */
  const twins = async (): Promise<string> => {
    const parser = DocxParser.createNewDocument('blank');
    const result = await new OperationEngine(await parser.getAST(), parser).executeBatch({
      operations: [{ action: 'insert', type: 'table', anchor: 'end', id: 'grid', headers: ['A', 'B', 'C'], rows: [['[Value]', '[Value]', '[Value]']] }, { action: 'style', target: 'grid:r2c1', placeholder: true }, { action: 'style', target: 'grid:r2c2', placeholder: true }, { action: 'style', target: 'grid:r2c3', placeholder: true }] as never,
    });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    const file = path.join(dir, 't.docx');
    fs.writeFileSync(file, parser.rezip());
    return file;
  };
  const left = async (file: string) => { const { parser, ast } = await load(file); return listPlaceholders(parser, ast).map((h) => h.text); };

  it('lists the placeholders when nothing is set', async () => {
    expect(await run(['fill', report()])).toBe(0);
    expect(out.join('\n')).toContain('[Client or audience]');
    expect(out.join('\n')).toContain('title');
  });

  it('fills by slot name and by the first words of the label; the filled text is no placeholder', async () => {
    const file = report();
    expect(await run(['fill', file, '--set', 'title=Q3 Review', '--set', 'client=Acme', '--set', 'Subtitle=Numbers'])).toBe(0);
    const remaining = await left(file);
    expect(remaining).not.toContain('[Client or audience]');
    expect(remaining).not.toContain('[Report title]');
    const body = (await texts(file)).join(' ');
    expect(body).toContain('Q3 Review');
    expect(body).toContain('Acme');
    expect(body).toContain('Numbers');
    expect(new DocxParser(fs.readFileSync(file)).readDocumentXml()).not.toMatch(/Placeholder"\/>(?:(?!<\/w:r>).)*Acme/s);
  });

  it('fills nothing when one name is unknown, and names what there is', async () => {
    const file = report();
    const before = fs.readFileSync(file);
    expect(await run(['fill', file, '--set', 'client=Acme', '--set', 'colour=red'])).not.toBe(0);
    expect(all()).toContain('colour');
    expect(all()).toContain('[Client or audience]');
    expect(fs.readFileSync(file).equals(before)).toBe(true);
  });

  it('lists for each placeholder a name that fills that one and no other', async () => {
    const file = path.join(dir, 'i.docx');
    fs.writeFileSync(file, DocxParser.createNewDocument('invoice').rezip());
    expect(await run(['fill', file])).toBe(0);
    const listed = [...out.join('\n').matchAll(/--set "([^"]+)=…" +(\[[^\]]*\])/g)].map((m) => ({ name: m[1], label: m[2] }));
    // The business and the client each have an [Email] place, and each has its own name.
    const emails = listed.filter((l) => l.label === '[Email]');
    expect(emails).toHaveLength(2);
    expect(emails[0].name).not.toBe(emails[1].name);
    const before = await left(file);
    expect(await run(['fill', file, '--set', `${emails[0].name}=a@b.example`])).toBe(0);
    const after = await left(file);
    expect(after.filter((t) => t === '[Email]')).toHaveLength(1);
    expect(after).toHaveLength(before.length - 1);
  });

  it('fills one place of a repeated label with name@target', async () => {
    const file = await twins();
    expect(await run(['fill', file, '--set', 'Value=10'])).not.toBe(0);
    const target = /(\S+:r\d+c\d+)/.exec(all())![1];
    const places = (await left(file)).filter((t) => t === '[Value]').length;
    expect(places).toBe(3);
    expect(await run(['fill', file, '--set', `value@${target}=10`])).toBe(0);
    expect((await left(file)).filter((t) => t === '[Value]')).toHaveLength(places - 1);
    expect(await run(['fill', file, '--set', 'value@nowhere=10'])).not.toBe(0);
  });

  it('a template gives each of its places a name of its own, so no name asks for --all', async () => {
    const file = report();
    expect(await run(['fill', file, '--set', 'value_2=10'])).toBe(0);
    expect((await left(file)).filter((t) => t === '[Value]')).toHaveLength(2);
  });

  it('asks for --all when a name stands for several places', async () => {
    const file = await twins();
    expect(await run(['fill', file, '--set', 'Value=10'])).not.toBe(0);
    expect(all()).toMatch(/--all/);
    expect(await run(['fill', file, '--set', 'Value=10', '--all'])).toBe(0);
    expect(await left(file)).not.toContain('[Value]');
  });
});
