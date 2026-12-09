/**
 * Row 75: the command line's `insert type:heading` shorthand keeps `trackChanges`, `author` and `date`, so a tracked
 * heading is a tracked insertion. Reject All then gives back the original document and Accept All keeps the heading.
 */
import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import AdmZip from 'adm-zip';
import { createBlankDocxBuffer, DocxParser } from '@attentionform/astra-engine';
import { run as runCli, EXIT_OK } from '../../packages/cli/src/cli';

async function setup() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-heading-'));
  const zip = new AdmZip(createBlankDocxBuffer('blank'));
  zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr)/, '<w:body><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>$1')));
  const file = path.join(dir, 'in.docx');
  fs.writeFileSync(file, zip.toBuffer());
  const parser = new DocxParser(zip.toBuffer());
  const ast = await parser.getAST();
  return { dir, file, anchor: (ast.sections[0].nodes as { id: string }[])[0].id };
}

const bodyOf = (file: string) => new AdmZip(file).readAsText('word/document.xml');
const texts = (xml: string) => [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''));

async function cli(args: string[]) {
  const originalLog = console.log;
  const originalError = console.error;
  try {
    console.log = () => {};
    console.error = () => {};
    return await runCli(args);
  } finally {
    console.log = originalLog;
    console.error = originalError;
  }
}

describe('astra batch with insert type:heading', () => {
  it('a tracked heading is tracked: reject gives the original, accept keeps the heading', async () => {
    const { dir, file, anchor } = await setup();
    const ops = path.join(dir, 'ops.json');
    fs.writeFileSync(ops, JSON.stringify([{ action: 'insert', type: 'heading', level: 2, anchor, position: 'after', text: 'New heading', trackChanges: true, author: 'Reviewer' }]));
    expect(await cli(['batch', file, ops, '--out', path.join(dir, 'tracked.docx')])).toBe(EXIT_OK);
    const tracked = bodyOf(path.join(dir, 'tracked.docx'));
    expect(tracked).toContain('<w:pStyle w:val="Heading2"/>');
    expect(tracked).toMatch(/<w:ins [^>]*w:author="Reviewer"/);
    expect(tracked).toMatch(/<w:pPr>[\s\S]*?<w:rPr><w:ins /);

    for (const [mode, expected] of [['rejectAll', ['one', 'two']], ['acceptAll', ['one', 'New heading', 'two']]] as const) {
      const resolveOps = path.join(dir, `${mode}.json`);
      fs.writeFileSync(resolveOps, JSON.stringify([{ action: 'trackedChange', operation: mode }]));
      expect(await cli(['batch', path.join(dir, 'tracked.docx'), resolveOps, '--out', path.join(dir, `${mode}.docx`)])).toBe(EXIT_OK);
      expect(texts(bodyOf(path.join(dir, `${mode}.docx`)))).toEqual(expected);
    }
  });

  it('an untracked heading is written without revision marks', async () => {
    const { dir, file, anchor } = await setup();
    const ops = path.join(dir, 'ops.json');
    fs.writeFileSync(ops, JSON.stringify([{ action: 'insert', type: 'heading', anchor, position: 'before', text: 'Plain heading' }]));
    expect(await cli(['batch', file, ops, '--out', path.join(dir, 'plain.docx')])).toBe(EXIT_OK);
    const xml = bodyOf(path.join(dir, 'plain.docx'));
    expect(xml).toContain('<w:pStyle w:val="Heading1"/>');
    expect(xml).not.toMatch(/<w:ins[ >]/);
    expect(texts(xml)).toEqual(['Plain heading', 'one', 'two']);
  });
});
