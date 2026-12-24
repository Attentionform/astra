import { describe, it, expect, beforeAll, afterAll, vi } from 'vitest';
import { mkdtempSync, rmSync, writeFileSync, readFileSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
// The supported root of the package, not the internal module that the test alias points the package name at.
import { Document, AstraError, BatchError, OoxmlValidationError, DocxParser, validateDocxBuffer, composeDocument, OperationEngine } from '../../packages/engine/src/index';
import { getHistory } from '@attentionform/astra-engine/history';
import { makeDocx } from '../helpers/make-docx';
import { headingOfNode } from '../../packages/engine/src/heading-style';

const texts = (doc: Document): string[] => doc.ast.sections.flatMap((s) => s.nodes).map((n) => n.metadata.text ?? '');

describe('Document: open, create, save, close (row 37)', () => {
  let dir: string;
  beforeAll(() => { dir = mkdtempSync(join(tmpdir(), 'astra-sdk-')); });
  afterAll(() => rmSync(dir, { recursive: true, force: true }));

  it('creates an empty document, edits it, and gives valid bytes that open again', async () => {
    const doc = await Document.create();
    await doc.addParagraph('Hello SDK');
    const bytes = await doc.toBuffer();
    expect((await validateDocxBuffer(bytes)).ok).toBe(true);
    const again = await Document.open(bytes);
    expect(texts(again)).toContain('Hello SDK');
    await doc.close();
    await again.close();
  });

  it('creates a document from Markdown and from a template', async () => {
    const doc = await Document.create({ markdown: '# Title\n\nBody text.\n' });
    expect(texts(doc)).toEqual(expect.arrayContaining(['Title', 'Body text.']));
    const report = await Document.create({ template: 'report' });
    expect((await validateDocxBuffer(await report.toBuffer())).ok).toBe(true);
  });

  it('opens from a path, saves in place and elsewhere, and reports dirty state', async () => {
    const file = join(dir, 'a.docx');
    writeFileSync(file, await (await Document.create({ markdown: 'One\n' })).toBuffer());
    const doc = await Document.open(file);
    expect(doc.isDirty).toBe(false);
    expect(doc.path).toBe(file);
    await doc.addParagraph('Two');
    expect(doc.isDirty).toBe(true);
    const saved = await doc.save();
    expect(saved.path).toBe(file);
    expect(doc.isDirty).toBe(false);
    const copy = join(dir, 'sub', 'copy.docx');
    await doc.save(copy);
    expect(doc.path).toBe(copy);
    expect(texts(await Document.open(copy))).toEqual(expect.arrayContaining(['One', 'Two']));
  });

  it('writes nothing next to the file unless history is asked for', async () => {
    const file = join(dir, 'nohist.docx');
    writeFileSync(file, await (await Document.create()).toBuffer());
    const doc = await Document.open(file);
    await doc.addParagraph('x');
    await doc.save();
    expect(existsSync(`${file}.astra`)).toBe(false);
    expect(existsSync(join(dir, '.astra'))).toBe(false);
  });

  it('records each save in the history when history is on', async () => {
    const file = join(dir, 'hist.docx');
    writeFileSync(file, await (await Document.create({ markdown: 'v1\n' })).toBuffer());
    const doc = await Document.open(file, { history: true });
    await doc.addParagraph('v2');
    const first = await doc.save();
    expect(first.commitId).toBeTruthy();
    await doc.addParagraph('v3');
    await doc.save();
    const entries = await getHistory(file);
    expect(entries.length).toBeGreaterThanOrEqual(3);
  });

  // A file that already has history (a second session, a program run twice, a file replaced outside ASTra) keeps it:
  // opening with history once failed with "History is already initialized" at the first save.
  it('keeps the history a file already has, and records a change made outside ASTra as a step', async () => {
    const file = join(dir, 'again.docx');
    writeFileSync(file, await (await Document.create({ markdown: 'v1\n' })).toBuffer());
    const first = await Document.open(file, { history: true });
    await first.addParagraph('v2');
    await first.save();
    await first.close();
    const before = (await getHistory(file)).length;
    // Replaced outside ASTra, then opened again with history.
    writeFileSync(file, await (await Document.create({ markdown: 'outside\n' })).toBuffer());
    const second = await Document.open(file, { history: true });
    await second.addParagraph('v3');
    const saved = await second.save();
    expect(saved.commitId).toBeTruthy();
    await second.close();
    const entries = await getHistory(file);
    expect(entries.length).toBe(before + 2);
    expect(entries.map((e) => e.message.trim())).toContain('Opened with the SDK');
  });

  // Blind evaluation ISS-19: the author option was not part of DocumentOpenOptions, and tracked changes said "ASTra".
  it('the author option names tracked changes that do not name their own, before and after a rollback', async () => {
    const doc = await Document.create({ markdown: 'First paragraph.\n\nSecond paragraph.\n', author: 'Reviewer A' });
    const first = (await doc.search('First paragraph')).matches[0]!.id!;
    const second = (await doc.search('Second paragraph')).matches[0]!.id!;
    await doc.replace(first, 'Changed by the default.', { trackChanges: true });
    await expect(doc.transaction(async (tx) => { await tx.replace('no-such-id', 'x'); })).rejects.toBeInstanceOf(AstraError);
    await doc.replace(second, 'Changed by B.', { trackChanges: true, author: 'Reviewer B' });
    const xml = doc.parser.readDocumentXml();
    expect(xml).toContain('w:author="Reviewer A"');
    expect(xml).toContain('w:author="Reviewer B"');
    expect(xml).not.toContain('w:author="ASTra"');
    await expect(Document.create({ author: '  ' })).rejects.toMatchObject({ code: 'E_VALIDATION' });
  });

  // Blind evaluation ISS-20, ISS-21, ISS-22 and ISS-23: the reading, export and checking that MCP has, on Document itself.
  it('reads windows, tracked changes and comments, exports Markdown and HTML, and validates without throwing', async () => {
    const doc = await Document.create({ markdown: '# Title\n\nAlpha one.\n\nBeta two.\n\nGamma three.\n', author: 'Reviewer' });
    expect(doc.isDirty).toBe(true); // created, never saved
    const beta = (await doc.search('Beta two')).matches[0]!.id!;
    await doc.replace(beta, 'Beta changed.', { trackChanges: true });
    const window = await doc.read({ fidelity: 'compact', aroundNode: beta, window: 1 });
    expect(window.toonText).toContain('Beta');
    expect(window.returnedNodes).toBeLessThan(window.totalNodes);
    const revisions = (await doc.listRevisions()) as { revisions: Array<{ author?: string }> };
    expect(JSON.stringify(revisions)).toContain('Reviewer');
    expect(await doc.listComments()).toBeDefined();
    expect(await doc.toMarkdown()).toContain('# Title');
    expect(await doc.toHtml()).toMatch(/<h1[^>]*>Title<\/h1>/);
    expect(await doc.validate()).toEqual({ valid: true, savable: true, errors: [], preExistingErrors: 0, introducedErrors: [] });
    await expect(doc.read({ aroundNode: 'no-such-id' })).rejects.toMatchObject({ code: 'E_VALIDATION' });
    const file = join(dir, 'dirty.docx');
    await doc.save(file);
    expect(doc.isDirty).toBe(false);
    // Bytes that were opened, not created, are not dirty until edited.
    const reopened = await Document.open(await doc.toBuffer());
    expect(reopened.isDirty).toBe(false);
  });

  it('a failed batch has a remedy in SDK terms, not a command-line one', async () => {
    const doc = await Document.create({ markdown: 'Text\n' });
    const err = await doc.replace('no-such-id', 'x').catch((e: unknown) => e);
    expect(err).toBeInstanceOf(AstraError);
    expect((err as AstraError).remedy).not.toMatch(/astra inspect/);
    expect((err as AstraError).remedy.length).toBeGreaterThan(10);
  });

  it('save without a path says what to do', async () => {
    const doc = await Document.create();
    await expect(doc.save()).rejects.toMatchObject({ code: 'E_STATE', remedy: expect.stringContaining('doc.save(') });
  });

  it('throws typed errors for bad bytes and for use after close', async () => {
    await expect(Document.open(Buffer.from('not a zip'))).rejects.toBeInstanceOf(AstraError);
    await expect(Document.open(join(dir, 'missing.docx'))).rejects.toMatchObject({ code: expect.stringMatching(/^E_/) });
    const doc = await Document.create();
    await doc.close();
    await doc.close();
    await expect(doc.addParagraph('x')).rejects.toMatchObject({ code: 'E_STATE' });
    expect(doc.closed).toBe(true);
  });

  it('refuses an output that an edit made invalid, and keeps working afterwards', async () => {
    const doc = await Document.create({ markdown: 'Text\n' });
    await expect(doc.toBuffer()).resolves.toBeInstanceOf(Buffer);
    // An element that the schema does not allow in the body, put in the tree as a faulty edit would.
    const first = doc.ast.sections[0].nodes[0].xml as Element;
    first.parentNode!.insertBefore(first.ownerDocument!.createElementNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'w:bogus'), first);
    await expect(doc.toBuffer()).rejects.toBeInstanceOf(OoxmlValidationError);
    // The refusal does not close the document: a second call gives the same answer, and the file is not written.
    await expect(doc.save(join(dir, 'refused.docx'))).rejects.toBeInstanceOf(OoxmlValidationError);
    expect(existsSync(join(dir, 'refused.docx'))).toBe(false);
  });

  it('tolerates the errors that the opened file already had, and refuses all of them with strictValidation', async () => {
    const broken = makeDocx({ body: '<w:p><w:r><w:t>text</w:t></w:r></w:p><w:bogus/>' });
    const doc = await Document.open(broken);
    await doc.addParagraph('added');
    const saved = await doc.save(join(dir, 'tolerated.docx'));
    expect(saved.toleratedErrors).toBeGreaterThan(0);
    const strict = await Document.open(broken, { strictValidation: true });
    await expect(strict.toBuffer()).rejects.toBeInstanceOf(OoxmlValidationError);
  });
});

describe('Document: edit methods and transactions (row 38)', () => {
  it('replaceText replaces in the whole document and replace edits one node', async () => {
    const doc = await Document.create({ markdown: 'Acme pays Acme.\n\nAcme again.\n' });
    const result = await doc.replaceText('Acme', 'Globex', { all: true });
    expect(result.success).toBe(true);
    expect(texts(doc).join('|')).not.toContain('Acme');
    const id = doc.ast.sections.flatMap((s) => s.nodes).find((n) => (n.metadata.text ?? '').includes('again'))!.id;
    await doc.replace(id, 'Done.');
    expect(texts(doc)).toContain('Done.');
  });

  it('addHeading, addParagraph, table and delete build the expected nodes', async () => {
    const doc = await Document.create();
    await doc.addHeading('Results', { level: 2 });
    await doc.addParagraph('Some text');
    await doc.table([['1', '2']], { headers: ['A', 'B'] });
    const tableId = doc.ast.sections.flatMap((s) => s.nodes).find((n) => n.type === 'table')!.id;
    expect(tableId).toBeTruthy();
    const heading = doc.ast.sections.flatMap((s) => s.nodes).find((n) => n.metadata.text === 'Results')!;
    expect(headingOfNode(heading)?.level).toBe(2);
    await doc.delete(heading.id);
    expect(texts(doc)).not.toContain('Results');
    await expect(doc.addHeading('x', { level: 12 })).rejects.toMatchObject({ code: 'E_VALIDATION' });
    await expect(doc.delete()).rejects.toMatchObject({ code: 'E_VALIDATION' });
  });

  it('a failed batch throws a BatchError with the engine result and changes nothing', async () => {
    const doc = await Document.create({ markdown: 'Keep me\n' });
    const before = texts(doc);
    const err = await doc
      .batch([
        { action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'new' },
        { action: 'replace', target: 'p_missing', text: 'x' },
      ])
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(BatchError);
    expect((err as BatchError).result.rollbackTriggered).toBe(true);
    expect((err as BatchError).code).toMatch(/^E_/);
    expect(texts(doc)).toEqual(before);
  });

  it('calls run one at a time, in the order that they were made', async () => {
    const doc = await Document.create();
    await Promise.all(['a', 'b', 'c', 'd'].map((t) => doc.addParagraph(t)));
    const added = texts(doc).filter((t) => ['a', 'b', 'c', 'd'].includes(t));
    expect(added).toEqual(['a', 'b', 'c', 'd']);
  });

  it('a failing call does not stop the calls after it', async () => {
    const doc = await Document.create();
    const first = doc.replace('p_missing', 'x');
    const second = doc.addParagraph('still works');
    await expect(first).rejects.toBeInstanceOf(BatchError);
    await second;
    expect(texts(doc)).toContain('still works');
  });

  it('a transaction applies all its edits, or none of them', async () => {
    const doc = await Document.create({ markdown: 'Start\n' });
    await doc.transaction(async (tx) => {
      await tx.addParagraph('one');
      await tx.addParagraph('two');
    });
    expect(texts(doc)).toEqual(expect.arrayContaining(['one', 'two']));
    const before = texts(doc);
    await expect(
      doc.transaction(async (tx) => {
        await tx.addParagraph('three');
        await tx.replaceText('Start', 'Begin');
        throw new Error('stop');
      }),
    ).rejects.toThrow('stop');
    expect(texts(doc)).toEqual(before);
    expect(doc.isDirty).toBe(true);
    await expect(
      doc.transaction(async (tx) => {
        await tx.addParagraph('four');
        await tx.replace('p_missing', 'x');
      }),
    ).rejects.toBeInstanceOf(BatchError);
    expect(texts(doc)).toEqual(before);
  });

  // Blind evaluation ISS-18: an aborted transaction gave every block a new id (md_0001 became 41E5F245), so ids a
  // caller held from before the transaction no longer resolved.
  it('the ids from before an aborted transaction still work after it', async () => {
    const doc = await Document.create({ markdown: '# Original\n\nKeep me unchanged.\n' });
    const before = await doc.inspect({ fidelity: 'compact' });
    const id = (await doc.search('Keep me unchanged')).matches[0]!.id!;
    await expect(
      doc.transaction(async (tx) => {
        await tx.addParagraph('Rolled back');
        await tx.replaceText('Keep me unchanged', 'MUTATED');
        throw new Error('abort');
      }),
    ).rejects.toThrow('abort');
    expect(await doc.inspect({ fidelity: 'compact' })).toBe(before);
    await doc.replace(id, 'Updated after abort');
    expect(texts(doc)).toContain('Updated after abort');
    await expect(
      doc.transaction(async (tx) => {
        await tx.addParagraph('Rolled back too');
        await tx.replace('p_missing', 'x');
      }),
    ).rejects.toBeInstanceOf(BatchError);
    await doc.replace(id, 'Updated again');
    expect(texts(doc)).toContain('Updated again');
  });

  it('other calls wait for a transaction, and a transaction object is dead after it ends', async () => {
    const doc = await Document.create();
    let leaked: Awaited<ReturnType<typeof doc.transaction>> | undefined;
    const order: string[] = [];
    const t = doc.transaction(async (tx) => {
      leaked = tx as never;
      await tx.addParagraph('in-tx');
      order.push('tx');
    });
    const after = doc.addParagraph('after-tx').then(() => order.push('after'));
    await Promise.all([t, after]);
    expect(order).toEqual(['tx', 'after']);
    await expect((leaked as unknown as { addParagraph(t: string): Promise<unknown> }).addParagraph('late')).rejects.toMatchObject({ code: 'E_STATE' });
  });

  it('sanitizedCopy returns a copy and leaves the document alone', async () => {
    const doc = await Document.open(await (await Document.create({ markdown: 'Text\n' })).toBuffer());
    const { buffer, report } = await doc.sanitizedCopy();
    expect(buffer.length).toBeGreaterThan(0);
    expect(report).toBeTruthy();
    expect(doc.isDirty).toBe(false);
  });

  it('lintStyle reports against a style guide', async () => {
    const doc = await Document.create({ markdown: '# T\n\ntext\n' });
    await expect(doc.lintStyle()).resolves.toBeInstanceOf(Array);
  });
});

describe('Document: search (row 39)', () => {
  it('finds text in the body, a table cell and a header, and follows edits', async () => {
    const doc = await Document.create({ markdown: 'Alpha paragraph\n\n| H1 | H2 |\n|---|---|\n| beta cell | x |\n' });
    const body = await doc.search('Alpha');
    expect(body.matches.length).toBe(1);
    const cell = await doc.search('beta');
    expect(cell.matches.length).toBe(1);
    await doc.replaceText('Alpha', 'Omega');
    expect((await doc.search('Alpha')).matches.length).toBe(0);
    expect((await doc.search('Omega')).matches.length).toBe(1);
    await expect(doc.search('')).rejects.toBeTruthy();
  });

  it('a search inside a transaction sees the transaction edits', async () => {
    const doc = await Document.create();
    await doc.transaction(async (tx) => {
      await tx.addParagraph('inside needle');
      expect((await tx.search('needle')).matches.length).toBe(1);
    });
  });
});

it('Document gives the same bytes as the raw engine for the same edit (parity)', async () => {
  const a = await Document.create({ markdown: 'Same\n' });
  await a.replaceText('Same', 'Edited');
  const b = DocxParser.createNewDocument('blank');
  await composeDocument(b, 'Same\n');
  const ast = await b.getAST();
  await new OperationEngine(ast, b).executeBatch({ operations: [{ action: 'replace', target: 'document', find: 'Same', text: 'Edited' }] });
  const ta = (await Document.open(await a.toBuffer())).ast.sections.flatMap((s) => s.nodes).map((n) => n.metadata.text);
  const tb = (await Document.open(b.rezip())).ast.sections.flatMap((s) => s.nodes).map((n) => n.metadata.text);
  expect(ta).toEqual(tb);
  void readFileSync;
});

describe('the strict operation gate and styled paragraphs', () => {
  it('refuses an unknown field as a BatchError, as the MCP server does, and changes nothing', async () => {
    const doc = await Document.create({ markdown: '# T\n\nBody\n' });
    const before = await doc.inspect({ fidelity: 'compact' });
    await expect(doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', text: 'x', bogus: 1 } as never])).rejects.toMatchObject({ name: 'BatchError', code: 'E_VALIDATION' });
    expect(await doc.inspect({ fidelity: 'compact' })).toBe(before);
  });

  it('addParagraph with a style gives a paragraph whose live label is the style', async () => {
    const doc = await Document.create({ markdown: '# T\n\nBody\n' });
    await doc.addParagraph('Sub', { style: 'Heading 2' });
    expect(await doc.inspect({ fidelity: 'compact' })).toMatch(/\| Heading2 \| Sub/);
  });
});

describe('insert with params.style (engine)', () => {
  it('the new paragraph reports its style at once, as it does after a reload', async () => {
    const doc = await Document.create({ markdown: '# T\n\nBody\n' });
    await doc.batch([{ action: 'insert', type: 'paragraph', anchor: 'end', position: 'after', text: 'Sub', params: { style: 'Heading 2' } } as never]);
    const live = (await doc.inspect({ fidelity: 'compact' })).split('\n').find((l) => l.includes('| Sub'));
    const reloaded = (await (await Document.open(await doc.toBuffer())).inspect({ fidelity: 'compact' })).split('\n').find((l) => l.includes('| Sub'));
    expect(live).toMatch(/\| Heading2 \| Sub/);
    // Only the id differs between a session and a reload.
    expect(live!.split(' | ').slice(1)).toEqual(reloaded!.split(' | ').slice(1));
  });

  it('a tracked styled insert is one insertion: Reject All removes the paragraph whole', async () => {
    const doc = await Document.create({ markdown: '# T\n\nBody\n' });
    await doc.addHeading('Added', { level: 2, trackChanges: true, author: 'Rev' } as never);
    await doc.batch([{ action: 'trackedChange', operation: 'rejectAll' } as never]);
    expect(await doc.inspect({ fidelity: 'compact' })).not.toContain('Added');
  });
});

describe('close and open (round 2 review)', () => {
  it('closing at the same time twice is allowed, as the documentation says, and a later call is E_STATE', async () => {
    const doc = await Document.create({ markdown: 'Text\n' });
    await expect(Promise.all([doc.close(), doc.close(), doc.close()])).resolves.toBeDefined();
    expect(doc.closed).toBe(true);
    await doc.close();
    await expect(doc.inspect()).rejects.toMatchObject({ code: 'E_STATE' });
  });

  it('close waits for the calls that came before it', async () => {
    const doc = await Document.create({ markdown: 'Text\n' });
    const edit = doc.addParagraph('Before close');
    await Promise.all([doc.close(), edit]);
    expect(doc.closed).toBe(true);
  });

  it('Document.open reads the file once and still saves back to it', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'astra-open-'));
    try {
      const made = await Document.create({ markdown: 'Original\n' });
      const file = join(dir, 'a.docx');
      await made.save(file);
      const fs = await import('node:fs');
      const spy = vi.spyOn(fs.default ?? fs, 'readFileSync');
      const opened = await Document.open(file);
      const reads = spy.mock.calls.filter((c) => String(c[0]) === file).length;
      spy.mockRestore();
      expect(reads).toBe(1);
      await opened.replaceText('Original', 'Changed');
      await opened.save();
      expect(texts(await Document.open(file))).toContain('Changed');
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
