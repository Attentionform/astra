/** With history off, going back says that no history is kept and how to turn it on; "save first" never helped. */
import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { AstraError, Document } from '../../packages/engine/src/index';

const dir = mkdtempSync(join(tmpdir(), 'astra-hoff-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('a document without history', () => {
  it('says so for every call that needs one, also after a save', async () => {
    const doc = await Document.create({ markdown: 'one' });
    await doc.save(join(dir, 'a.docx'));
    for (const call of [() => doc.revert({ steps: 1 }), () => doc.previewRevert({ steps: 1 }), () => doc.redo()]) {
      const failure = await call().then(() => null, (e: AstraError) => e);
      expect(failure?.code).toBe('E_NOT_FOUND');
      expect(failure?.message).toContain('keeps no history');
      expect(failure?.remedy).toContain('history: true');
      expect(failure?.remedy).not.toMatch(/save\(\) first|save_document/);
    }
    await expect(doc.history()).resolves.toBeTruthy();
    await doc.close();
  });

  it('reports the original as not kept because there is no history', async () => {
    const doc = await Document.create({ markdown: 'one' });
    await doc.save(join(dir, 'b.docx'));
    const history = (await doc.history()) as { original: { available: boolean; reason: string } };
    expect(history.original).toEqual({ available: false, reason: 'no-history' });
    await doc.close();
  });
});
