/**
 * After a compose, the result lists the placeholders that are still in the document (template rule R8): the bracketed text of a built-in
 * template that the Markdown did not fill, and a Word content control that still shows its placeholder text. Each entry names the edit target,
 * so an agent fills it with `replace` and `find`, and the next listing no longer has it.
 */
import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { DocxParser, OperationEngine, composeDocument, listPlaceholders } from '../../packages/engine/src/internal';
import { Document } from '../../packages/engine/src/index';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

async function composed(template: string, markdown: string) {
  const parser = DocxParser.createNewDocument(template as never);
  const result = await composeDocument(parser, markdown);
  return { parser, result };
}

describe('placeholdersRemaining after compose', () => {
  it('lists what the Markdown did not fill in the report template, with a target an edit can use', async () => {
    const { parser, result } = await composed('report', '# Q3 Review\n\nRevenue grew.\n');
    expect(result.success).toBe(true);
    const texts = (result.placeholdersRemaining ?? []).map((p) => p.text);
    expect(texts).toContain('[Client or audience]');
    expect(texts).toContain('[Author or team]');
    expect(texts).toContain('[Date]');
    expect(texts.some((t) => t.startsWith('[Subtitle:'))).toBe(true);
    // The title was filled from the Markdown, and the placeholder body was replaced.
    expect(texts).not.toContain('[Report title]');
    expect(texts.some((t) => t.startsWith('[Summarise the purpose'))).toBe(false);

    const date = result.placeholdersRemaining!.find((p) => p.text === '[Date]')!;
    expect(date.part).toBe('word/document.xml');
    const engine = new OperationEngine(await parser.getAST(), parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: date.target!, find: '[Date]', text: '11 December 2026' }] });
    expect(edit.success).toBe(true);
    const after = (await listPlaceholders(parser, await parser.getAST())).map((p) => p.text);
    expect(after).not.toContain('[Date]');
    expect(after).toContain('[Client or audience]');
  });

  it('names the slot when the title slot is still a placeholder', async () => {
    const { result } = await composed('report', 'Revenue grew.\n');
    const title = (result.placeholdersRemaining ?? []).find((p) => p.text === '[Report title]');
    expect(title?.slot).toBe('title');
  });

  it('lists a placeholder in a table cell by its cell address', async () => {
    const { parser, result } = await composed('invoice', 'Thank you for your business.\n');
    const amount = (result.placeholdersRemaining ?? []).find((p) => p.text === '[Amount]');
    expect(amount?.target).toMatch(/^t_[^:]+:r\d+c\d+/);
    const engine = new OperationEngine(await parser.getAST(), parser);
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: amount!.target!, find: '[Amount]', text: '$1,200.00' }] });
    expect(edit.success).toBe(true);
  });

  it('lists a placeholder in a header by the header paragraph id', async () => {
    const { parser, result } = await composed('novel', 'It was a cold morning.\n');
    const inHeader = (result.placeholdersRemaining ?? []).filter((p) => /^word\/header\d*\.xml$/.test(p.part));
    expect(inHeader.length).toBeGreaterThan(0);
    const engine = new OperationEngine(await parser.getAST(), parser);
    const first = inHeader[0]!;
    const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: first.target!, find: first.text, text: 'Writer' }] });
    expect(edit.success).toBe(true);
    expect((await listPlaceholders(parser, await parser.getAST())).filter((p) => p.part === first.part && p.target === first.target && p.text === first.text)).toHaveLength(
      inHeader.filter((p) => p.target === first.target && p.text === first.text).length - 1,
    );
  });

  it('lists a content control that shows its placeholder text', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await composeDocument(parser, 'Intro.\n');
    const zip = new AdmZip(parser.rezip());
    // An inline plain-text control as Word writes it, the text not styled, and one more after it in the same paragraph.
    const control = (text: string) => `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
    const xml = zip.readAsText('word/document.xml').replace(/<w:sectPr\b/, `<w:p>${control('Click or tap here to enter text.')}<w:r><w:t xml:space="preserve"> and </w:t></w:r>${control('Choose an item.')}</w:p><w:sectPr`);
    zip.updateFile('word/document.xml', Buffer.from(xml));
    const reopened = new DocxParser(zip.toBuffer());
    expect((await listPlaceholders(reopened, await reopened.getAST())).map((p) => p.text)).toEqual(['Click or tap here to enter text.', 'Choose an item.']);
  });

  it('lists a block-level content control, and one in a table cell, with targets an edit can use', async () => {
    const parser = DocxParser.createNewDocument('blank');
    await composeDocument(parser, 'Intro.\n');
    const zip = new AdmZip(parser.rezip());
    const block = (text: string) => `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${block('Enter a name.')}</w:tc></w:tr></w:tbl>`;
    const xml = zip.readAsText('word/document.xml').replace(/<w:sectPr\b/, `${block('Enter a date.')}${table}<w:p/><w:sectPr`);
    zip.updateFile('word/document.xml', Buffer.from(xml));
    const reopened = new DocxParser(zip.toBuffer());
    const found = listPlaceholders(reopened, await reopened.getAST());
    expect(found.map((p) => p.text)).toEqual(['Enter a date.', 'Enter a name.']);
    const engine = new OperationEngine(await reopened.getAST(), reopened);
    for (const p of found) {
      const edit = await engine.executeBatch({ operations: [{ action: 'replace', target: p.target!, find: p.text, text: 'filled' }] });
      expect(edit.success, JSON.stringify(edit.errors)).toBe(true);
    }
  });

  it('has no list for a document without placeholders', async () => {
    const { result } = await composed('blank', '# Notes\n\nPlain text with [brackets] that are not a placeholder.\n');
    expect(result.placeholdersRemaining).toBeUndefined();
  });

  it('Document.create with Markdown keeps the compose result, and Document.compose returns the list', async () => {
    const doc = await Document.create({ template: 'report', markdown: '# Q3 Review\n\nRevenue grew.\n' });
    const remaining = doc.composeResult?.placeholdersRemaining ?? [];
    expect(remaining.map((p) => p.text)).toContain('[Client or audience]');
    const client = remaining.find((p) => p.text === '[Client or audience]')!;
    await doc.batch([{ action: 'replace', target: client.target!, find: client.text, text: 'Board of directors' }]);
    const again = await doc.compose('More detail.\n');
    expect((again.placeholdersRemaining ?? []).map((p) => p.text)).not.toContain('[Client or audience]');
    expect((await Document.create()).composeResult).toBeUndefined();
    await doc.close();
  });

  it('MCP compose_document returns the list with session targets', async () => {
    const kit = createAgentToolkit({ profile: 'full' });
    const made = (await kit.call('new_document', { template: 'memo' })) as { result: { sessionId: string } };
    const composedResult = (await kit.call('compose_document', { sessionId: made.result.sessionId, markdown: 'Please approve the budget.\n' })) as {
      result: { placeholdersRemaining?: Array<{ text: string; target?: string; kind: string }> };
    };
    const recipient = composedResult.result.placeholdersRemaining?.find((p) => p.text === '[Recipient]');
    expect(recipient).toMatchObject({ kind: 'cell' });
    const edit = (await kit.call('execute_batch', {
      sessionId: made.result.sessionId,
      operations: [{ action: 'replace', target: recipient!.target, find: '[Recipient]', text: 'Finance team' }],
    })) as { ok: boolean };
    expect(edit.ok).toBe(true);
    await kit.closeAll();
  });
});
