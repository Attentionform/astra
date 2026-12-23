import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { makeDocx } from '../../../tests/helpers/make-docx';

/** `astra search` reads the whole document and has the same options as the MCP tool. */
const CLI_JS = path.resolve(__dirname, '..', 'dist', 'cli.js');
const run = (args: string[]) => {
  const r = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8' });
  return { status: r.status ?? 99, stdout: r.stdout ?? '', stderr: r.stderr ?? '' };
};
const p = (text: string, style?: string): string => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;

describe('astra search over the whole document', () => {
  let dir: string;
  let doc: string;

  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-search-doc-'));
    doc = path.join(dir, 'd.docx');
    const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>';
    const body = p('Terms', 'Heading1') + Array.from({ length: 60 }, (_, i) => p(`clause ${i} token`)).join('') + p(`${'a'.repeat(33)}b`);
    fs.writeFileSync(doc, makeDocx({ styles, body, header: p('Running header Acme'), footer: p('Footer Acme') }));
  });
  afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

  it('finds text in a header and a footer and names the part', () => {
    const r = run(['search', doc, 'Acme']);
    expect(r.status).toBe(0);
    expect(r.stdout).toContain('word/header1.xml');
    expect(r.stdout).toContain('word/footer1.xml');
    expect(r.stdout).toContain('2 matches');
  });

  it('pages with --offset and shows the heading path', () => {
    const first = run(['--json', 'search', doc, 'token', '--limit', '25']);
    const a = JSON.parse(first.stdout);
    expect(a).toMatchObject({ total: 60, count: 25, nextOffset: 25 });
    expect(a.matches[0].headingPath).toEqual(['Terms']);
    const last = JSON.parse(run(['--json', 'search', doc, 'token', '--limit', '25', '--offset', '50']).stdout);
    expect(last).toMatchObject({ total: 60, count: 10, offset: 50 });
    expect(last.nextOffset).toBeUndefined();
    expect(run(['search', doc, 'token', '--limit', '25', '--offset', '25']).stdout).toContain('25 of 60 matches (from 26); --offset 50 shows the next ones');
  });

  it('--regex reads a pattern, and a pattern that never finishes is stopped with E_QUOTA', () => {
    expect(run(['search', doc, 'clause 5\\d token', '--regex']).stdout).toContain('10 matches');
    const started = Date.now();
    const slow = run(['search', doc, '(a+)+$', '--regex']);
    expect(Date.now() - started).toBeLessThan(5000);
    expect(slow.status).toBe(1);
    expect(slow.stderr + slow.stdout).toContain('E_QUOTA');
  });

  it('--case-sensitive and --section narrow the hits', () => {
    expect(run(['search', doc, 'CLAUSE 1 ']).stdout).toContain('1 match');
    expect(run(['search', doc, 'CLAUSE 1 ', '--case-sensitive']).stdout).toContain('0 matches');
    expect(run(['search', doc, 'token', '--section', 'no such heading']).stdout).toContain('0 matches');
    expect(run(['search', doc, 'token', '--section', 'terms', '--limit', '1']).stdout).toContain('1 of 60 matches');
  });

  it('bad flag values exit 2', () => {
    expect(run(['search', doc, 'x', '--offset', '-1']).status).toBe(2);
    expect(run(['search', doc, 'x', '--scope', 'nowhere']).status).toBe(2);
    expect(run(['search', doc, 'x', '--limit', '501']).status).toBe(2);
  });
});
