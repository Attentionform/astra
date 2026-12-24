/**
 * An HR assistant fills in a new-starter form as a form author really lays one out: labels and values separated by
 * tabs, an address over several lines, a footnote beside a field, a logo in the signature line and empty cells
 * that carry their own font.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { validateDocxBuffer } from '@attentionform/astra-engine';
import { inlinePicture, makeDocx } from '../helpers/make-docx';
import { visibleShape } from '../helpers/same-content';
import { Workspace, paragraphs } from './harness';

const label = (text: string) => `<w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r>`;
const value = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;

const FORM = makeDocx({
  logo: true,
  footnotes: '<w:footnote w:id="1"><w:p><w:r><w:t>As written in the passport.</w:t></w:r></w:p></w:footnote>',
  body: [
    p(label('New starter form')),
    p(`${label('Name:')}<w:r><w:tab/></w:r>${value('FULLNAME')}`),
    p(`${label('Start date:')}<w:r><w:tab/></w:r>${value('DATE')}`),
    p(`${label('Address:')}<w:r><w:br/></w:r>${value('STREET')}<w:r><w:br/></w:r>${value('CITY')}`),
    p(`${label('Legal name:')}<w:r><w:footnoteReference w:id="1"/></w:r>${value('LEGALNAME')}`),
    p(`${label('Signed:')}<w:r>${inlinePicture()}</w:r>${value('SIGNER')}`),
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>Department</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:pPr><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:color w:val="1F4E79"/></w:rPr></w:pPr></w:p></w:tc></w:tr></w:tbl>',
    p(''),
  ].join(''),
});

const ws = new Workspace();

beforeAll(() => {
  ws.write('form.docx', FORM);
});

afterAll(() => ws.dispose());

const xml = (name: string) => new AdmZip(ws.read(name)).readAsText('word/document.xml');

/** The paragraph containing `needle` as a reader sees it, and which part of it is bold. */
function line(name: string, needle: string): { text: string; bold: string } {
  for (const block of visibleShape(ws.read(name))) {
    if (block.kind !== 'paragraph') continue;
    const text = block.runs.map((r) => r.text).join('');
    if (text.includes(needle)) return { text, bold: block.runs.filter((r) => /(^| )b=/.test(r.format)).map((r) => r.text).join('').replace('[footnoteReference]', '') };
  }
  throw new Error(`no paragraph contains ${needle}`);
}

async function fill(from: string, to: string, needle: string, text: string) {
  const id = await ws.find(from, needle);
  await ws.batch(from, [{ action: 'replace', target: id, text }], ['--out', to]);
}

describe('filling in a new-starter form', () => {
  it('writes every value into its field', async () => {
    await fill('form.docx', 'f1.docx', 'FULLNAME', 'Name:\tPriya Raman');
    await fill('f1.docx', 'f2.docx', 'DATE', 'Start date:\t4 January 2027');
    const text = paragraphs(ws.read('f2.docx')).join('\n').replace(/\s+/g, ' ');
    expect(text).toContain('Priya Raman');
    expect(text).toContain('4 January 2027');
    expect((await validateDocxBuffer(ws.read('f2.docx'))).ok).toBe(true);
    ws.keep('form', 'f2.docx');
  });

  it('shows the tabs and line breaks of the form when it is inspected', async () => {
    const { stdout } = await ws.ok(['inspect', 'form.docx']);
    expect(stdout).toContain('Name:\\\\tFULLNAME');
    expect(stdout).toContain('Address:\\\\nSTREET\\\\nCITY');
  });

  it('keeps the tab between a label and its value', async () => {
    await fill('form.docx', 'tab.docx', 'FULLNAME', 'Name:\tPriya');
    expect(line('tab.docx', 'Priya').text).toBe('Name:\tPriya');
    expect(xml('tab.docx')).toContain('<w:tab/>');
  });

  it('writes a new line in a value as a line break', async () => {
    await fill('form.docx', 'addr.docx', 'STREET', 'Address:\n12 Quay Street\nBristol');
    expect(xml('addr.docx')).not.toMatch(/<w:t[^>]*>[^<]*\n[^<]*<\/w:t>/);
  });

  it('leaves the footnote mark between its label and the value', async () => {
    await fill('form.docx', 'note.docx', 'LEGALNAME', 'Legal name:Priya');
    expect(line('note.docx', 'Priya').text).toBe('Legal name:[footnoteReference]Priya');
  });

  it('leaves the signature picture between its label and the name', async () => {
    await fill('form.docx', 'logo.docx', 'SIGNER', 'Signed:P.Raman');
    expect(line('logo.docx', 'Raman').text).toBe('Signed:[drawing]P.Raman');
  });

  it('keeps the label bold when the value after it changes', async () => {
    await fill('form.docx', 'bold.docx', 'LEGALNAME', 'Legal name:Priya');
    expect(line('bold.docx', 'Priya').bold).toBe('Legal name:');
  });

  it('uses the font of an empty cell for the text typed into it', async () => {
    const { json } = await ws.ok(['search', 'form.docx', 'Department']);
    const table = String(json.matches[0].id).split(':')[0];
    await ws.batch('form.docx', [{ action: 'table', operation: 'updateCell', target: table, rowIndex: 1, columnIndex: 2, text: 'Finance' }], ['--out', 'dept.docx']);
    const run = xml('dept.docx').match(/<w:r>(?:(?!<\/w:r>).)*Finance<\/w:t>/s)?.[0] ?? '';
    expect(run).toContain('Courier New');
  });
});
