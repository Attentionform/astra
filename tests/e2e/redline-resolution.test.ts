/**
 * Accept All and Reject All through the command line say what they resolved and what they left. The batch used to
 * print `BATCH OK` and nothing else, so a file written with revisions still in it looked finished.
 */
import { afterAll, describe, expect, it } from 'vitest';
import { Workspace } from './harness';
import { makeDocx } from '../helpers/make-docx';

const ws = new Workspace();
afterAll(() => ws.dispose());

const stamp = (id: number) => `w:id="${id}" w:author="A" w:date="2026-01-01T00:00:00Z"`;
// Markers around deleted content that ASTra does not resolve (it names them instead).
const STUCK = `<w:p><w:customXmlDelRangeStart ${stamp(1)}/><w:r><w:delText>gone</w:delText></w:r><w:customXmlDelRangeEnd w:id="1"/></w:p>`;
const INSERTED = `<w:p><w:ins ${stamp(2)}><w:r><w:t>added</w:t></w:r></w:ins></w:p>`;

describe('accept and reject through the command line', () => {
  it('reports what was resolved when nothing is left', async () => {
    ws.write('clean.docx', makeDocx({ body: INSERTED }));
    const ops = ws.write('accept.json', JSON.stringify([{ action: 'trackedChange', operation: 'acceptAll' }]));
    const result = await ws.cli(['batch', 'clean.docx', ops, '--out', 'clean-out.docx', '--force']);
    expect(result.code, result.stderr).toBe(0);
    expect(result.json.revisionResolution.resolved).toBeGreaterThan(0);
    expect(result.json.revisionResolution.unresolved).toEqual([]);
  });

  it('lists the revisions it could not resolve, in the JSON and on the error stream', async () => {
    ws.write('stuck.docx', makeDocx({ body: INSERTED + STUCK }));
    const ops = ws.write('accept2.json', JSON.stringify([{ action: 'trackedChange', operation: 'acceptAll' }]));
    const result = await ws.cli(['batch', 'stuck.docx', ops, '--out', 'stuck-out.docx', '--force']);
    expect(result.code, result.stderr).toBe(0);
    const left = result.json.revisionResolution.unresolved;
    expect(left.length).toBeGreaterThan(0);
    expect(left[0].reason).toBeTruthy();
    expect(result.json.revisionResolution.resolved).toBeGreaterThan(0);
    expect(result.stderr).toMatch(/could not be resolved and are still in the file/);
  });
});
