import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { makeDocx } from '../../../tests/helpers/make-docx';

/** `astra export` shows the final view of a redline by default, and the original with --view original. */
const CLI_JS = path.resolve(__dirname, '..', 'dist', 'cli.js');
const run = (args: string[]) => {
  const r = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8' });
  return { status: r.status ?? 99, stdout: r.stdout ?? '', stderr: r.stderr ?? '' };
};
const STAMP = 'w:author="Eli" w:date="2026-01-01T00:00:00Z"';
const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const gone = (text: string, id: number): string => cell(`<w:p><w:pPr><w:rPr><w:del w:id="${id}" ${STAMP}/></w:rPr></w:pPr><w:del w:id="${id + 1}" ${STAMP}><w:r><w:delText>${text}</w:delText></w:r></w:del></w:p>`);
const body =
  `<w:p><w:r><w:t>Terms</w:t></w:r></w:p>` +
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
  `<w:tr>${cell('<w:p><w:r><w:t>Item</w:t></w:r></w:p>')}${cell('<w:p><w:r><w:t>Cost</w:t></w:r></w:p>')}</w:tr>` +
  `<w:tr><w:trPr><w:del w:id="31" ${STAMP}/></w:trPr>${gone('Travel', 41)}${gone('300', 43)}</w:tr>` +
  `<w:tr>${cell('<w:p><w:r><w:t>Hotel</w:t></w:r></w:p>')}${cell('<w:p><w:r><w:t>450</w:t></w:r></w:p>')}</w:tr></w:tbl>`;

describe('astra export --view', () => {
  let dir: string;
  let doc: string;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-export-view-'));
    doc = path.join(dir, 'redline.docx');
    fs.writeFileSync(doc, makeDocx({ body }));
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('the default is the final view: the deleted row is not left behind as an empty row', () => {
    const out = path.join(dir, 'final.md');
    expect(run(['export', doc, '--format', 'markdown', '-o', out]).status).toBe(0);
    const md = fs.readFileSync(out, 'utf8');
    expect(md).not.toContain('Travel');
    expect(md.split('\n').filter((l) => l.startsWith('|'))).toHaveLength(3);
  });

  it('--view original brings the deleted row back', () => {
    const out = path.join(dir, 'original.html');
    expect(run(['export', doc, '--format', 'html', '--view', 'original', '-o', out]).status).toBe(0);
    expect(fs.readFileSync(out, 'utf8')).toContain('Travel');
  });

  it('a bad view, or a view with a PDF, exits 2', () => {
    expect(run(['export', doc, '--format', 'html', '--view', 'draft']).status).toBe(2);
    expect(run(['export', doc, '--format', 'pdf', '--view', 'final']).status).toBe(2);
  });
});
