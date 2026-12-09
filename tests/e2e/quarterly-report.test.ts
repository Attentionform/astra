/**
 * An analyst asks an agent for a quarterly report: headings, prose, a table, a chart, footnotes, a running header
 * with page numbers and a table of contents, then a two-column layout and a PDF to send.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import AdmZip from 'adm-zip';
import { existsSync } from 'node:fs';
import { hasExportPdfBackend, validateDocxBuffer } from '@attentionform/astra-engine';
import { Agent, Workspace, knownDefect, paragraphs } from './harness';

const SECTIONS = ['Executive summary', 'Revenue by region', 'Operating costs', 'Customer retention', 'Outlook for next quarter'];
const SENTENCE = 'Performance stayed within the range agreed at the start of the year, with variations explained below. ';

const ws = new Workspace();
let agent: Agent;
let sessionId = '';

beforeAll(async () => {
  agent = await Agent.start(ws.dir);
  await agent.ok('new_document', { outPath: ws.path('report.docx') });
  sessionId = (await agent.ok('open_document', { path: ws.path('report.docx'), summaryOnly: true })).sessionId;
});

afterAll(async () => {
  await agent?.close();
  ws.dispose();
});

const xml = (part = 'word/document.xml') => new AdmZip(ws.read('report.docx')).readAsText(part);

describe('building a quarterly report', () => {
  it('writes the body, table, chart, notes, header and page numbers in one request', async () => {
    const markdown = ['# Quarterly report, Q4', ''];
    for (const [index, title] of SECTIONS.entries()) {
      markdown.push(`## ${title}`, '');
      for (let n = 1; n <= 6; n++) markdown.push(`${title}, point ${n}. ${SENTENCE.repeat(3)}`, '');
      if (index === 1) markdown.push('| Region | Q3 | Q4 |', '|---|---|---|', '| North | 4.1 | 4.6 |', '| South | 3.8 | 3.7 |', '| West | 2.2 | 2.9 |', '');
    }
    await agent.ok('compose_document', { sessionId, markdown: markdown.join('\n') });
    const operations = [
      { action: 'headerFooter', operation: 'set', targetType: 'header', text: 'Northwind Analytics | Confidential' },
      { action: 'field', operation: 'insertPageNumber', target: 'footer' },
    ];
    const result = await agent.ok('execute_batch', { sessionId, operations });
    expect(result.appliedCount).toBe(operations.length);

    const point = (await agent.ok('search_content', { sessionId, query: 'Revenue by region, point 1.' })).matches[0].id;
    await agent.ok('execute_batch', {
      sessionId,
      operations: [
        { action: 'footnote', anchor: point, text: 'Regional figures are unaudited.' },
        { action: 'chart', operation: 'insert', anchor: point, chartType: 'column', title: 'Revenue by region', categories: ['North', 'South', 'West'], series: [{ name: 'Q4', values: [4.6, 3.7, 2.9] }] },
      ],
    });
    await agent.ok('save_document', { sessionId });
    expect((await validateDocxBuffer(ws.read('report.docx'))).ok).toBe(true);
    ws.keep('report', 'report.docx');
  }, 120_000);

  it('adds a table of contents that lists exactly the headings of the report', async () => {
    const title = (await agent.ok('search_content', { sessionId, query: 'Quarterly report, Q4' })).matches[0].id;
    await agent.ok('execute_batch', { sessionId, operations: [{ action: 'field', operation: 'insertTOC', anchor: title, position: 'after', title: 'Contents', levels: 2 }] });
    await agent.ok('save_document', { sessionId });
    const text = paragraphs(ws.read('report.docx')).join('\n');
    expect(text).not.toContain('Key Findings & Clinical Impact');
    for (const section of SECTIONS) expect(text.split(section).length, `${section} appears in the contents and as a heading`).toBeGreaterThan(2);
    ws.keep('report', 'report.docx');
  });

  // `insert type:heading` exists only on the command line, so this part of the job is done there.
  knownDefect(2, 'lists headings that were added in the same request as the contents', async () => {
    await ws.ok(['create', 'same-batch.docx']);
    await ws.batch('same-batch.docx', [
      { action: 'insert', type: 'paragraph', anchor: 'end', text: 'Opening.' },
    ]);
    const opening = await ws.find('same-batch.docx', 'Opening.');
    await ws.batch('same-batch.docx', [
      { action: 'insert', type: 'heading', level: 1, anchor: opening, position: 'after', text: 'Findings' },
      { action: 'field', operation: 'insertTOC', anchor: opening, position: 'before', title: 'Contents' },
    ]);
    const text = paragraphs(ws.read('same-batch.docx')).join('\n');
    expect(text).not.toContain('Key Findings & Clinical Impact');
    expect(text.split('Findings').length - 1).toBe(2);
  });

  it('finds the confidentiality line in the running header', async () => {
    const { matches } = await agent.ok('search_content', { sessionId, query: 'Confidential', scope: 'all' });
    expect(matches.length).toBeGreaterThan(0);
    expect(matches.some((m: { part: string }) => /header|footer/.test(m.part))).toBe(true);
  });

  knownDefect(10, 'keeps the chart inside its column after switching to two columns', async () => {
    await agent.ok('execute_batch', { sessionId, operations: [{ action: 'section', operation: 'setColumns', columns: 2, spacing: 720 }] });
    await agent.ok('save_document', { sessionId });
    const widths = [...xml().matchAll(/<wp:extent cx="(\d+)"/g)].map((m) => Number(m[1]));
    expect(widths.length).toBeGreaterThan(0);
    // Letter or A4 with one-inch margins and two columns leaves under 3.2 inches per column.
    for (const cx of widths) expect(cx).toBeLessThanOrEqual(3.2 * 914400);
  });

  it.skipIf(!hasExportPdfBackend())('produces a PDF to send', async () => {
    await agent.ok('export_document', { sessionId, format: 'pdf', outPath: ws.path('report.pdf'), renderer: 'libreoffice' });
    expect(existsSync(ws.path('report.pdf'))).toBe(true);
    const pdf = ws.read('report.pdf');
    expect(pdf.subarray(0, 5).toString()).toBe('%PDF-');
    expect(pdf.length).toBeGreaterThan(20_000);
    ws.keep('report', 'report.pdf');
  }, 180_000);
});
