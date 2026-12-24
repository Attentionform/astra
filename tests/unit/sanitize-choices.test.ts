/**
 * One meaning of "sanitize" in every way in: unseen data is always removed, tracked changes, comments and macros only as the caller says, the
 * visible text only with `redactPii`, and a document that was sanitized does not get its author back at a later save.
 */
import { describe, it, expect, beforeAll, afterAll, vi, afterEach } from 'vitest';
import { mkdtempSync, rmSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AdmZip from 'adm-zip';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { Document, AstraError } from '../../packages/engine/src/index';
import { run } from '../../packages/cli/src/cli';

let dir: string;
let original: Buffer;
const TEXT = 'Contact jane@acme.com or +1 415 555 0134. Price is 100.';

beforeAll(async () => {
  dir = mkdtempSync(join(tmpdir(), 'astra-sanitize-'));
  const doc = await Document.create({ author: 'Jane Lawyer' });
  await doc.addParagraph(TEXT);
  await doc.replaceText('100', '90', { trackChanges: true });
  const target = (await doc.search('Contact')).matches[0].id!;
  await doc.batch([{ action: 'comment', operation: 'insert', target, text: 'SECRET floor price is 80' }]);
  original = await doc.toBuffer();
  await doc.close();
  writeFileSync(join(dir, 'in.docx'), original);
});
afterAll(() => rmSync(dir, { recursive: true, force: true }));
afterEach(() => vi.restoreAllMocks());

const xml = (buf: Buffer): string => new AdmZip(buf).getEntries().filter((e) => e.entryName.endsWith('.xml')).map((e) => e.getData().toString('utf8')).join('');
const holds = (buf: Buffer) => {
  const all = xml(buf);
  return { author: all.includes('Jane Lawyer'), changes: /<w:(ins|del) /.test(all), comment: all.includes('SECRET'), email: all.includes('jane@acme.com') };
};
const fresh = () => Document.open(Buffer.from(original), { author: 'Jane Lawyer' });

describe('Document.sanitize', () => {
  it('refuses, unchanged, and lists everything it needs a choice for', async () => {
    const doc = await fresh();
    const failure = await doc.sanitize().then(() => null, (err: AstraError & { details?: any }) => err);
    expect(failure?.code).toBe('E_NEEDS_CHOICE');
    expect(failure?.message).toContain('1 comment');
    expect(failure?.message).not.toContain('SECRET');
    expect(holds(await doc.toBuffer())).toEqual({ author: true, changes: true, comment: true, email: true });
    await doc.close();
  });

  it('profile recipient removes the review data and keeps the visible text', async () => {
    const doc = await fresh();
    const report = await doc.sanitize({ profile: 'recipient' });
    expect(holds(await doc.toBuffer())).toEqual({ author: false, changes: false, comment: false, email: true });
    expect(report.strippedComments).toBe(1);
    expect(report.kept).toEqual({ revisions: 0, comments: 0, macroParts: [], hiddenText: 0 });
    expect(report.bodyTextRedacted).toBe(false);
    await doc.close();
  });

  it('keeps what it is told to keep, and redacts the text only when asked', async () => {
    const doc = await fresh();
    const report = await doc.sanitize({ revisions: 'keep', comments: 'keep', redactPii: true });
    expect(holds(await doc.toBuffer())).toEqual({ author: false, changes: true, comment: true, email: false });
    expect(report.kept.comments).toBe(1);
    expect(report.bodyTextRedacted).toBe(true);
    await doc.close();
  });

  it('sanitizedCopy leaves the document alone', async () => {
    const doc = await fresh();
    const { buffer } = await doc.sanitizedCopy({ profile: 'recipient' });
    expect(holds(buffer).comment).toBe(false);
    expect(holds(await doc.toBuffer()).comment).toBe(true);
    await doc.close();
  });

  it('a document with nothing to choose needs no choice', async () => {
    const doc = await Document.create({ markdown: 'Plain.' });
    await expect(doc.sanitize()).resolves.toMatchObject({ kept: { revisions: 0, comments: 0 } });
    await doc.close();
  });
});

describe('the tool sanitize_document', () => {
  it('answers E_NEEDS_CHOICE with what it found, and does not put the author back at a later save, also after a reopen', async () => {
    const kit = createAgentToolkit({ roots: [dir], profile: 'full', author: 'Legal Ops' });
    const made = await kit.call('new_document', { outPath: 'tool.docx' });
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    await kit.call('compose_document', { sessionId, markdown: 'Text.' });
    await kit.call('execute_batch', { sessionId, operations: [{ action: 'replace', target: 'document', find: 'Text', text: 'Words', trackChanges: true }] });
    const refused = await kit.call('sanitize_document', { sessionId });
    expect(refused.ok).toBe(false);
    expect((refused as { error: any }).error).toMatchObject({ code: 'E_NEEDS_CHOICE', details: { requiredOptions: ['revisions'], found: { comments: 0 } } });
    const done = await kit.call('sanitize_document', { sessionId, profile: 'recipient' });
    expect(done.ok, JSON.stringify(done)).toBe(true);
    await kit.call('save_document', { sessionId });
    const core = () => new AdmZip(readFileSync(join(dir, 'tool.docx'))).readAsText('docProps/core.xml');
    expect(core()).not.toContain('Legal Ops');
    await kit.call('close_document', { sessionId });
    const again = await kit.call('open_document', { path: 'tool.docx' });
    const second = (again as { result: { sessionId: string } }).result.sessionId;
    await kit.call('execute_batch', { sessionId: second, operations: [{ action: 'insert', anchorNodeId: 'end', element: { type: 'paragraph', text: 'More.' } }] });
    await kit.call('save_document', { sessionId: second });
    expect(core()).not.toContain('Legal Ops');
    await kit.closeAll();
  });
});

describe('astra sanitize', () => {
  const said = () => ({ out: vi.mocked(console.log).mock.calls.map(String).join('\n'), err: vi.mocked(console.error).mock.calls.map(String).join('\n') });
  const quiet = () => {
    vi.spyOn(console, 'log').mockImplementation(() => undefined);
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
  };

  it('writes nothing and names the flags when a choice is missing', async () => {
    quiet();
    await expect(run(['--json', 'sanitize', join(dir, 'in.docx'), join(dir, 'none.docx')])).resolves.toBe(1);
    const reply = JSON.parse(said().out);
    expect(reply).toMatchObject({ code: 'E_NEEDS_CHOICE', requiredOptions: ['revisions', 'comments'] });
    expect(reply.remedy).toContain('--revisions accept|keep');
    expect(() => readFileSync(join(dir, 'none.docx'))).toThrow();
  });

  it('--profile recipient writes a clean copy with the text kept', async () => {
    quiet();
    await expect(run(['sanitize', join(dir, 'in.docx'), join(dir, 'out.docx'), '--profile', 'recipient'])).resolves.toBe(0);
    expect(holds(readFileSync(join(dir, 'out.docx')))).toEqual({ author: false, changes: false, comment: false, email: true });
    expect(said().out).toContain('comments=1 ');
  });

  it('says what a removed flag is now', async () => {
    quiet();
    await expect(run(['sanitize', join(dir, 'in.docx'), join(dir, 'x.docx'), '--client-safe'])).resolves.toBe(2);
    expect(said().err).toContain('--profile recipient --redact-pii');
  });
});

describe('earlier versions in history', () => {
  it('Document.sanitize and astra sanitize say that history still holds them', async () => {
    const file = join(dir, 'held.docx');
    writeFileSync(file, original);
    const doc = await Document.open(file, { history: true });
    await doc.addParagraph('Another line.');
    await doc.save();
    await expect(doc.sanitize({ profile: 'recipient' })).resolves.toMatchObject({ historyRetained: true });
    await doc.close();
    vi.spyOn(console, 'log').mockImplementation(() => undefined);
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    await expect(run(['sanitize', file, join(dir, 'held-out.docx'), '--profile', 'recipient'])).resolves.toBe(0);
    expect(vi.mocked(console.error).mock.calls.map(String).join('\n')).toContain('.astra');
  });

  it('says nothing about history where there is none', async () => {
    const doc = await fresh();
    await expect(doc.sanitize({ profile: 'recipient' })).resolves.toMatchObject({ historyRetained: false });
    await doc.close();
  });
});
