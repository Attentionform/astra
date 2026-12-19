// What a batch must keep true whatever safety copies it makes: only the edited block gets a new version, and a
// failed batch and a dry run leave every part as it was, also on files whose rows and drawings have no ids yet.
import { beforeAll, describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, type DocumentAST } from '@attentionform/astra-engine';
import { Document } from '../../packages/engine/src/index';

const files = new Map<string, Buffer>();
/** The document as another program writes it: no ids on paragraphs, rows or drawings. */
const withoutIds = (bytes: Buffer) => {
  const zip = new AdmZip(bytes);
  const xml = zip.readAsText('word/document.xml').replace(/\s(?:w14:paraId|w14:textId|wp14:anchorId|wp14:editId)="[0-9A-Fa-f]{8}"/g, '');
  zip.updateFile('word/document.xml', Buffer.from(xml));
  return zip.toBuffer();
};

beforeAll(async () => {
  const md = 'Alpha.\n\n| A | B |\n|---|---|\n| c | d |\n\nBeta.\n\n- one\n- two\n\nGamma.\n';
  files.set('made here', await (await Document.create({ markdown: md })).toBuffer());
  files.set('without ids', withoutIds(files.get('made here')!));
  const counted = await Document.create({ markdown: md });
  await counted.batch([{ action: 'headerFooter', operation: 'set', targetType: 'footer', text: 'Page {page} of {pages}' }] as never);
  files.set('footer counting pages', await counted.toBuffer());
  const twins = new AdmZip(files.get('made here')!);
  const twin = '<w:p w14:paraId="11111111"><w:r><w:t>twin</w:t></w:r></w:p>';
  const xml = twins.readAsText('word/document.xml');
  twins.updateFile('word/document.xml', Buffer.from(xml.replace('<w:sectPr', `${twin}${twin}<w:sectPr`)));
  files.set('repeated ids', twins.toBuffer());
});

const open = async (name: string) => {
  const parser = new DocxParser(files.get(name)!);
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const nodes = () => ast.sections.flatMap((s) => s.nodes);
  const alpha = nodes().find((n) => String(n.metadata?.text ?? '').startsWith('Alpha'))!.id;
  return { parser, ast, engine, nodes, alpha };
};
const parts = (parser: DocxParser) => [...parser.capturePackageSnapshot()].map(([name, data]) => `${name} ${data.toString('base64')}`).sort();
const identity = (ast: DocumentAST) => ast.sections.map((s) => [s.id, s.version, s.nodes.map((n) => [n.id, n.version, n.checksum, String(n.xml)])]);

describe.each(['made here', 'without ids', 'footer counting pages', 'repeated ids'])('a batch on a file %s', (name) => {
  it('gives only the edited block a new version', async () => {
    const d = await open(name);
    const before = d.nodes().map((n) => `${n.id}@${n.version}`);
    const result = await d.engine.executeBatch({ operations: [{ action: 'replace', target: d.alpha, text: 'Changed.' }] as never });
    expect(result.errors).toEqual([]);
    expect(d.nodes().map((n) => `${n.id}@${n.version}`)).toEqual(before.map((line) => (line === `${d.alpha}@1` ? `${d.alpha}@2` : line)));
  });

  it.each(['failed', 'dry run'])('leaves every part and block as before when %s', async (kind) => {
    const d = await open(name);
    const before = { parts: parts(d.parser), identity: identity(d.ast) };
    const edit = { action: 'replace', target: d.alpha, text: 'Changed.' };
    const result = await d.engine.executeBatch(
      (kind === 'failed' ? { operations: [edit, { action: 'delete', target: 'no_such_block', strict: true }] } : { operations: [edit], dryRun: true }) as never,
    );
    expect(result.success).toBe(kind === 'dry run');
    expect({ parts: parts(d.parser), identity: identity(d.ast) }).toEqual(before);
  });

  it.each(['failed', 'dry run'])('is saved after a %s batch as it would be without one', async (kind) => {
    const saved = (parser: DocxParser) => {
      const zip = new AdmZip(parser.rezip({ duplicateParaIds: 'renumber' }));
      return zip.getEntries().map((e) => `${e.entryName} ${e.getData().toString('base64')}`).sort();
    };
    const plain = await open(name);
    const tried = await open(name);
    const edit = { action: 'replace', target: tried.alpha, text: 'Changed.' };
    const result = await tried.engine.executeBatch(
      (kind === 'failed' ? { operations: [edit, { action: 'delete', target: 'no_such_block', strict: true }] } : { operations: [edit], dryRun: true }) as never,
    );
    expect(result.success).toBe(kind === 'dry run');
    expect(saved(tried.parser)).toEqual(saved(plain.parser));
  });

  it('leaves every part and block as before when a single operation fails', async () => {
    const d = await open(name);
    const before = { parts: parts(d.parser), identity: identity(d.ast) };
    await expect((async () => d.engine.execute({ action: 'replace', target: 'no_such_block', text: 'x' } as never))()).rejects.toThrow();
    expect({ parts: parts(d.parser), identity: identity(d.ast) }).toEqual(before);
  });
});
