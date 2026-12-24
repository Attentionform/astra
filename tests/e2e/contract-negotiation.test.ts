/**
 * A services agreement goes through a negotiation: our lawyer redlines it and asks a question, the other side
 * answers and counters, we decide change by change, and a clean copy goes to the client.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { validateDocxBuffer } from '@attentionform/astra-engine';
import { contentDifferences } from '../helpers/same-content';
import { Agent, Workspace, paragraphs } from './harness';

const OURS = 'Dana Reviewer';
const THEIRS = 'Sam Counsel';

const AGREEMENT = `# Services Agreement

This agreement is made between **Northwind Analytics Ltd** (the "Supplier") and **Harbour Logistics plc** (the "Client").

## 1. Services

The Supplier shall provide the reporting services described in Schedule 1.

## 2. Payment

The Client shall pay each invoice within thirty (30) days of receipt.

Late payments accrue interest at 2% per month.

## 3. Liability

The Supplier's total liability shall not exceed the fees paid in the preceding six (6) months.

## 4. Termination

Either party may terminate this agreement on ninety (90) days written notice.

The Client may not terminate during the first year.

## Schedule 1: Fees

| Service | Frequency | Fee (GBP) |
|---|---|---|
| Dashboard build | Once | 12,000 |
| Monthly reporting | Monthly | 2,400 |
| Support | Monthly | 600 |
`;

const ws = new Workspace();
let agent: Agent;

beforeAll(async () => {
  ws.write('agreement.md', AGREEMENT);
  await ws.ok(['import', 'agreement.md', '-o', 'original.docx']);
  agent = await Agent.start(ws.dir);
});

afterAll(async () => {
  await agent?.close();
  ws.dispose();
});

async function open(name: string, author: string): Promise<string> {
  return (await agent.ok('open_document', { path: ws.path(name), author, summaryOnly: true })).sessionId;
}

async function idOf(sessionId: string, query: string): Promise<string> {
  const { matches } = await agent.ok('search_content', { sessionId, query });
  expect(matches, `"${query}" should be found once`).toHaveLength(1);
  return matches[0].id;
}

describe('a contract negotiation between two reviewers', () => {
  it('our reviewer redlines the payment, liability and termination clauses and asks a question', async () => {
    const sessionId = await open('original.docx', OURS);
    const payment = await idOf(sessionId, 'within thirty (30) days');
    const liability = await idOf(sessionId, 'total liability');
    const lockIn = await idOf(sessionId, 'during the first year');
    const interest = await idOf(sessionId, 'Late payments');
    const tracked = { trackChanges: true, author: OURS };

    const result = await agent.ok('execute_batch', {
      sessionId,
      operations: [
        { action: 'replace', target: payment, text: 'The Client shall pay each invoice within forty-five (45) days of receipt.', ...tracked },
        { action: 'replace', target: liability, text: "The Supplier's total liability shall not exceed the fees paid in the preceding twelve (12) months.", ...tracked },
        { action: 'delete', target: lockIn, ...tracked },
        { action: 'insert', type: 'paragraph', anchor: interest, position: 'after', text: 'Disputed amounts accrue no interest while the dispute is open.', ...tracked },
        { action: 'comment', operation: 'insert', target: liability, text: 'Can you accept twelve months here?', author: OURS },
      ],
    });
    expect(result.appliedCount).toBe(5);
    expect(result.revisionsPending).toBeGreaterThanOrEqual(4);
    await agent.ok('save_document', { sessionId, outPath: ws.path('redline-1.docx') });
    await agent.ok('close_document', { sessionId });
    ws.keep('contract', 'redline-1.docx');
  });

  it('rejecting every change of the redline brings back every original sentence', async () => {
    await ws.batch('redline-1.docx', [{ action: 'trackedChange', operation: 'rejectAll' }], ['--out', 'rejected.docx']);
    const written = (name: string) => paragraphs(ws.read(name)).filter((p) => p !== '');
    expect(written('rejected.docx')).toEqual(written('original.docx'));
  });

  it('rejecting every change of the redline gives the original agreement back exactly', () => {
    // The question we asked stays; nothing else may differ.
    const differences = contentDifferences(ws.read('original.docx'), ws.read('rejected.docx'), { allowAddedDefinitions: true });
    expect(differences.filter((d) => !d.includes('comment'))).toEqual([]);
  });

  it('the other side reads the changes, answers the question and counters', async () => {
    const sessionId = await open('redline-1.docx', THEIRS);
    const review = await agent.ok('inspect_document', { sessionId, include: ['revisions', 'comments'] });
    const shown = JSON.stringify(review);
    expect(shown).toContain(OURS);
    expect(shown).toContain('Can you accept twelve months here?');

    const comment = shown.match(/"(?:id|commentId)":"?(\d+)"?[^}]*Can you accept/)?.[1] ?? '0';
    const termination = await idOf(sessionId, 'ninety (90) days');
    await agent.ok('execute_batch', {
      sessionId,
      operations: [
        { action: 'comment', operation: 'reply', target: comment, text: 'Nine months is our limit.', author: THEIRS },
        { action: 'replace', target: termination, text: 'Either party may terminate this agreement on sixty (60) days written notice.', trackChanges: true, author: THEIRS },
      ],
    });
    await agent.ok('save_document', { sessionId, outPath: ws.path('redline-2.docx') });
    await agent.ok('close_document', { sessionId });
    ws.keep('contract', 'redline-2.docx');
  });

  it('a search of the redline does not offer the deleted clause as if it were still there, and finds it on request', async () => {
    const { json } = await ws.ok(['search', 'redline-2.docx', 'during the first year']);
    expect(json.matches).toHaveLength(0);
    const withDeleted = await ws.ok(['search', 'redline-2.docx', 'during the first year', '--include-deleted']);
    expect(withDeleted.json.matches.length).toBeGreaterThan(0);
    for (const hit of withDeleted.json.matches) expect(['deleted', 'changed']).toContain(hit.revision);
  });

  it('we accept our own changes and reject theirs, one author at a time', async () => {
    await ws.batch(
      'redline-2.docx',
      [
        { action: 'trackedChange', operation: 'accept', author: OURS },
        { action: 'trackedChange', operation: 'reject', author: THEIRS },
      ],
      ['--out', 'agreed.docx'],
    );
    const text = paragraphs(ws.read('agreed.docx')).join('\n');
    expect(text).toContain('forty-five (45) days');
    expect(text).toContain('twelve (12) months');
    expect(text).toContain('Disputed amounts accrue no interest');
    expect(text).toContain('ninety (90) days');
    expect(text).not.toContain('during the first year');
    expect(text).not.toContain('sixty (60)');
    expect((await validateDocxBuffer(ws.read('agreed.docx'))).ok).toBe(true);
    ws.keep('contract', 'agreed.docx');
  });

  it('the copy for the client carries no revisions, comments or reviewer names', async () => {
    await ws.ok(['sanitize', 'agreed.docx', 'client.docx', '--profile', 'recipient', '--redact-pii']);
    const { default: AdmZip } = await import('adm-zip');
    const everything = new AdmZip(ws.read('client.docx'))
      .getEntries()
      .filter((e) => e.entryName.endsWith('.xml'))
      .map((e) => e.getData().toString('utf8'))
      .join('\n');
    expect(everything).not.toContain(OURS);
    expect(everything).not.toContain(THEIRS);
    expect(everything).not.toContain('Nine months is our limit');
    expect(everything).not.toMatch(/<w:(ins|del)\b/);
    expect(paragraphs(ws.read('client.docx')).join('\n')).toContain('Northwind Analytics Ltd');
    ws.keep('contract', 'client.docx');
  });
});
