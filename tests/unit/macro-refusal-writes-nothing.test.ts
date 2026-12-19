// A batch that is refused because of the output name writes nothing: no output and no backup.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { run } from '../../packages/cli/src/cli';
import { DocxParser } from '../../packages/engine/src/index';
import { runWithStdin } from '../helpers/cli-stdin';

let dir: string;
let input: string;
let written: string[];

function macroDocx(): Buffer {
  const base = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  base.addFile('word/vbaProject.bin', Buffer.from('fake-vba-bytes', 'utf8'));
  const rels = 'word/_rels/document.xml.rels';
  base.updateFile(rels, Buffer.from(base.readAsText(rels).replace('</Relationships>', '<Relationship Id="rMacro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')));
  const types = base.readAsText('[Content_Types].xml');
  base.updateFile('[Content_Types].xml', Buffer.from(types.replace('<Default ', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default ')));
  return base.toBuffer();
}

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-macro-backup-'));
  input = path.join(dir, 'in.docm');
  fs.writeFileSync(input, macroDocx());
  written = [];
  for (const stream of [process.stdout, process.stderr]) vi.spyOn(stream, 'write').mockImplementation(((chunk: unknown) => (written.push(String(chunk)), true)) as never);
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

const ops = (value: unknown): string => {
  const file = path.join(dir, 'ops.json');
  fs.writeFileSync(file, JSON.stringify(value));
  return file;
};
const said = (): string => [...vi.mocked(console.log).mock.calls, ...vi.mocked(console.error).mock.calls].join(' ') + written.join(' ');
const left = (): string[] => fs.readdirSync(dir).filter((name) => name !== 'in.docm' && name !== 'ops.json').sort();

describe('a refused output name writes nothing', () => {
  it('for a batch that only clears the document', async () => {
    const code = await run(['batch', input, ops([{ action: 'clearDoc' }]), '--allow-macros', '--out', path.join(dir, 'out.docx'), '--backup']);
    expect(code).toBe(2);
    expect(left()).toEqual([]);
    // The refusal is the one about the output name, not some other one.
    expect(said()).toContain('.docm');
  });

  it('for a batch with edits', async () => {
    const code = await run(['batch', input, ops([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'x' }]), '--allow-macros', '--out', path.join(dir, 'out.docx'), '--backup']);
    expect(code).toBe(2);
    expect(left()).toEqual([]);
    // The refusal is the one about the output name, not some other one.
    expect(said()).toContain('.docm');
  });

  it('for a stream', async () => {
    const line = `${JSON.stringify({ operations: [{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'x' }] })}\n`;
    const code = await runWithStdin(['batch', input, '-', '--stream', '--allow-macros', '--out', path.join(dir, 'out.docx'), '--backup'], line);
    expect(code).toBe(1);
    expect(left()).toEqual([]);
    expect(said()).toContain('.docm');
  });
});
