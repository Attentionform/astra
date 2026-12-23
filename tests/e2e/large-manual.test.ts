/**
 * An agent maintains a long operations manual (about 150 pages): it finds every mention of a renamed team, corrects
 * them, checks that nothing else moved, and can undo the change.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { validateDocxBuffer } from '@attentionform/astra-engine';
import { untouchedDifferences } from '../helpers/same-content';
import { Agent, Workspace, paragraphs } from './harness';

const CHAPTERS = 120;
const FILLER = 'Operators record each action in the shift log and confirm the reading with a second person before continuing. ';

function manual(): string {
  const out = ['# Operations manual', ''];
  for (let c = 1; c <= CHAPTERS; c++) {
    out.push(`## Procedure ${c}`, '');
    for (let s = 1; s <= 6; s++) out.push(`Step ${c}.${s}: ${FILLER.repeat(2)}`, '');
    out.push(`Escalate procedure ${c} to the Facilities Desk if a reading is out of range.`, '');
    if (c % 10 === 0) out.push('| Reading | Limit |', '|---|---|', `| Pressure ${c} | 4.2 bar |`, `| Temperature ${c} | 80 C |`, '');
  }
  return out.join('\n');
}

const ws = new Workspace();
let agent: Agent;

beforeAll(async () => {
  ws.write('manual.md', manual());
  await ws.ok(['import', 'manual.md', '-o', 'manual.docx']);
  agent = await Agent.start(ws.dir);
}, 120_000);

afterAll(async () => {
  await agent?.close();
  ws.dispose();
});

describe('maintaining a long manual', () => {
  const ids: string[] = [];

  it('finds a mention near the end by searching, within a few seconds', async () => {
    const { sessionId } = await agent.ok('open_document', { path: ws.path('manual.docx'), summaryOnly: true });
    const started = Date.now();
    const { matches } = await agent.ok('search_content', { sessionId, query: `Escalate procedure ${CHAPTERS - 1} ` });
    expect(matches).toHaveLength(1);
    expect(Date.now() - started).toBeLessThan(5_000);
    await agent.ok('close_document', { sessionId });
  }, 60_000);

  it('can reach every one of the mentions of the team, page by page', async () => {
    const { sessionId } = await agent.ok('open_document', { path: ws.path('manual.docx'), summaryOnly: true });
    const ids: string[] = [];
    let offset = 0;
    let total = 0;
    for (;;) {
      const page = await agent.ok('search_content', { sessionId, query: 'Facilities Desk', offset });
      total = page.total;
      ids.push(...page.matches.map((m: { id: string }) => m.id));
      if (page.nextOffset === undefined) break;
      offset = page.nextOffset;
    }
    await agent.ok('close_document', { sessionId });
    expect(total).toBe(CHAPTERS);
    expect(new Set(ids).size).toBe(CHAPTERS);
  });

  it('renames the team in every chapter in one batch', async () => {
    for (let c = 1; c <= CHAPTERS; c++) {
      const { json } = await ws.ok(['search', 'manual.docx', `Escalate procedure ${c} to`]);
      ids.push(json.matches[0].id);
    }
    expect(new Set(ids).size).toBe(CHAPTERS);
    const started = Date.now();
    await ws.batch(
      'manual.docx',
      ids.map((target, i) => ({ action: 'replace', target, text: `Escalate procedure ${i + 1} to the Estates Team if a reading is out of range.` })),
      ['--out', 'renamed.docx'],
    );
    expect(Date.now() - started).toBeLessThan(60_000);
    const text = paragraphs(ws.read('renamed.docx')).join('\n');
    expect(text).not.toContain('Facilities Desk');
    expect(text.match(/Estates Team/g)).toHaveLength(CHAPTERS);
    expect((await validateDocxBuffer(ws.read('renamed.docx'))).ok).toBe(true);
    ws.keep('manual', 'renamed.docx');
  }, 300_000);

  it('changes nothing but those sentences', () => {
    const before = paragraphs(ws.read('manual.docx'));
    const after = paragraphs(ws.read('renamed.docx'));
    expect(after).toHaveLength(before.length);
    expect(before.filter((p, i) => p !== after[i])).toHaveLength(CHAPTERS);
    const differences = untouchedDifferences(ws.read('manual.docx'), ws.read('renamed.docx'), { changedParts: ['word/document.xml'] });
    expect(differences.filter((d) => !d.includes('Facilities Desk') && !d.startsWith('block'))).toEqual([]);
    expect(differences.filter((d) => d.startsWith('block'))).toHaveLength(CHAPTERS);
  });

  it('keeps every id after saving, so the agent can carry on where it was', async () => {
    const id = await ws.find('renamed.docx', `Escalate procedure 77 to`);
    expect(id).toBe(ids[76]);
  });

  it('can undo the rename', async () => {
    await ws.ok(['history', 'renamed.docx', '--init']);
    await ws.batch('renamed.docx', [{ action: 'replace', target: ids[0], text: 'Temporary wording.' }]);
    await ws.ok(['revert', 'renamed.docx']);
    expect(paragraphs(ws.read('renamed.docx')).join('\n')).not.toContain('Temporary wording.');
  }, 60_000);
});
