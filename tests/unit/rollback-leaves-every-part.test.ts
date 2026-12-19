// A failed batch and a dry run leave every part of the package and every block as they were, whatever the edit was.
// Each edit is also run alone and has to succeed, so that no case passes because the edit itself was refused.
import { beforeAll, describe, expect, it } from 'vitest';
import { DocxParser, OperationEngine, type DocumentAST } from '@attentionform/astra-engine';
import { Document } from '../../packages/engine/src/index';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

let bytes: Buffer;
beforeAll(async () => {
  const doc = await Document.create({ markdown: '# Title\n\nAlpha paragraph.\n\nBeta paragraph.\n\n- one\n- two\n\n| A | B |\n|---|---|\n| c | d |\n\n## Second\n\nGamma paragraph.\n\nA note.[^1]\n\n[^1]: The note.\n' });
  const id = (start: string) => doc.ast.sections.flatMap((s) => s.nodes).find((n) => String(n.metadata?.text ?? '').startsWith(start))!.id;
  await doc.batch([
    { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Head' },
    { action: 'comment', operation: 'insert', target: id('Beta'), text: 'A comment' },
    { action: 'replace', target: id('Gamma'), text: 'Gamma tracked.', trackChanges: true },
  ] as never);
  bytes = await doc.toBuffer();
});

const open = async () => {
  const parser = new DocxParser(bytes);
  const ast = await parser.getAST();
  const engine = new OperationEngine(ast, parser);
  const nodes = ast.sections.flatMap((s) => s.nodes);
  const id = (start: string) => nodes.find((n) => String(n.metadata?.text ?? '').startsWith(start))!.id;
  const table = nodes.find((n) => n.type === 'table')!.id;
  return { parser, ast, engine, id, table };
};
type Session = Awaited<ReturnType<typeof open>>;

/** Everything a caller or a save can see. */
const state = (parser: DocxParser, ast: DocumentAST) => ({
  parts: [...parser.capturePackageSnapshot()].map(([name, data]) => `${name} ${data.toString('base64')}`).sort(),
  blocks: ast.sections.map((s) => [s.id, s.version, s.nodes.map((n) => [n.id, n.version, n.checksum, String(n.xml), JSON.stringify(n.metadata)])]),
  maps: JSON.stringify([ast.metadata, Object.keys(ast.styles), Object.keys(ast.numbering.abstractNum), Object.keys(ast.numbering.concreteNum), ast.relationships, ast.headers, ast.footers, Object.keys(ast.mediaFiles), ast.settings, ast.sectPrFlags, ast.nextChangeId], (_, v) => (v && typeof v === 'object' && 'nodeType' in v ? String(v) : v)),
});

const EDITS: Array<[string, (s: Session) => Record<string, unknown>]> = [
  ['replace', (s) => ({ action: 'replace', target: s.id('Alpha'), text: 'Changed.' })],
  ['tracked replace', (s) => ({ action: 'replace', target: s.id('Alpha'), text: 'Changed.', trackChanges: true })],
  ['replace across the document', () => ({ action: 'replace', target: 'document', find: 'paragraph', text: 'line', all: true })],
  ['insert a paragraph', (s) => ({ action: 'insert', type: 'paragraph', anchor: s.id('Beta'), position: 'after', text: 'New.' })],
  ['insert a table', () => ({ action: 'insert', type: 'table', anchor: 'end', position: 'after', rows: [['x', 'y']] })],
  ['make a list', (s) => ({ action: 'list', operation: 'create', target: s.id('Alpha'), listType: 'numbered' })],
  ['delete', (s) => ({ action: 'delete', target: s.id('Beta') })],
  ['add a table row', (s) => ({ action: 'table', operation: 'addRow', target: s.table, data: ['e', 'f'] })],
  ['edit a cell', (s) => ({ action: 'replace', target: `${s.table}:r1c1`, text: 'Z' })],
  ['footnote', (s) => ({ action: 'footnote', anchor: s.id('Alpha'), text: 'Another note' })],
  ['comment', (s) => ({ action: 'comment', operation: 'insert', target: s.id('Alpha'), text: 'Hm' })],
  ['header', () => ({ action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Other head' })],
  ['even page footer', () => ({ action: 'headerFooter', operation: 'set', targetType: 'footer', pageType: 'even', text: 'Even' })],
  ['page setup', () => ({ action: 'pageSetup', orientation: 'landscape' })],
  ['section break', (s) => ({ action: 'insert', type: 'sectionBreak', anchor: s.id('Beta'), position: 'after' })],
  ['paragraph style', (s) => ({ action: 'namedStyle', operation: 'apply', styleName: 'Heading2', target: s.id('Alpha') })],
  ['picture', () => ({ action: 'image', operation: 'insert', anchor: 'end', position: 'after', fileData: PNG.split(',')[1], width: 914400, height: 914400 })],
  ['accept changes', () => ({ action: 'trackedChange', operation: 'acceptAll' })],
];

const GHOST = { action: 'delete', target: 'no_such_block', strict: true };

describe.each(EDITS)('%s', (_name, edit) => {
  it('succeeds alone', async () => {
    const s = await open();
    const result = await s.engine.executeBatch({ operations: [edit(s)] as never });
    expect(result.errors).toEqual([]);
    expect(result.success).toBe(true);
  });

  it('leaves no trace when a later operation fails', async () => {
    const s = await open();
    const before = state(s.parser, s.ast);
    const result = await s.engine.executeBatch({ operations: [edit(s), GHOST] as never });
    expect(result.rollbackTriggered).toBe(true);
    expect(state(s.parser, s.ast)).toEqual(before);
  });

  it('leaves no trace as a dry run', async () => {
    const s = await open();
    const before = state(s.parser, s.ast);
    const result = await s.engine.executeBatch({ operations: [edit(s)] as never, dryRun: true });
    expect(result.success).toBe(true);
    expect(state(s.parser, s.ast)).toEqual(before);
  });
});
