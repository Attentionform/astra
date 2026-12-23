// Style findings: a built-in template under a bundled guide has none, and every way of saving says the ones a document has.
import { describe, expect, it, vi } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Document } from '../../packages/engine/src/api/document';
import { run } from '../../packages/cli/src/cli/run';
import { createAgentToolkit } from '../../packages/engine/src/agent/toolkit';
import { TEMPLATE_NAMES, listStyleGuides, resolveStyleGuide } from '../../packages/engine/src/internal';

const guides = listStyleGuides().map((g) => g.name);
const config = (name: string) => resolveStyleGuide(name).config;

describe('a built-in template under a bundled guide', () => {
  it.each(TEMPLATE_NAMES.flatMap((template) => guides.map((guide) => [template, guide] as const)))('%s with %s saves with no header contrast finding', async (template, guide) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-style-'));
    const kit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const made = await kit.call('new_document', { outPath: 'd.docx', template, styleGuide: guide });
    expect(made.ok).toBe(true);
    const sessionId = (made as { result: { sessionId: string } }).result.sessionId;
    await kit.call('compose_document', { sessionId, markdown: '# Title\n\nWords.\n\n| a |\n|---|\n| 1 |\n' });
    const saved = (await kit.call('save_document', { sessionId })) as { ok: boolean; result: { styleWarnings?: { rule: string; message: string }[] } };
    expect(saved.ok).toBe(true);
    expect((saved.result.styleWarnings ?? []).filter((w) => w.rule === 'table-header-contrast')).toEqual([]);
    await kit.closeAll();
    fs.rmSync(dir, { recursive: true, force: true });
  });
});

describe('a header cell with a dark fill', () => {
  it('has a finding when its text cannot be read, and save() says it', async () => {
    const doc = await Document.create({ engine: { styleGuide: config('corporate') } });
    await doc.batch([{ action: 'insert', type: 'table', id: 'dark', anchor: 'end', headers: ['Name'], rows: [['x']] }]);
    const xml = (doc.sessionParts().ast.sections[0].nodes.find((n) => n.type === 'table')!.xml as Element);
    for (const [tag, attr, value] of [['w:shd', 'w:fill', '111111'], ['w:color', 'w:val', '000000']] as const) {
      const all = xml.getElementsByTagName(tag);
      for (let i = 0; i < all.length; i++) all[i].setAttribute(attr, value);
    }
    const findings = await doc.lintStyle();
    expect(findings.map((w) => w.rule)).toContain('table-header-contrast');
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-style-'));
    const file = path.join(dir, 'a.docx');
    expect((await doc.save(file)).styleWarnings).toEqual(findings);
    await doc.close();

    // The command line says the same after it writes, in the same shape.
    for (const args of [['batch', file, '--append', 'more'], ['compose', file, path.join(dir, 'part.md')]]) {
      fs.writeFileSync(path.join(dir, 'part.md'), 'More words.\n');
      const printed: string[] = [];
      const log = vi.spyOn(console, 'log').mockImplementation((line: string) => void printed.push(line));
      const write = vi.spyOn(process.stdout, 'write').mockImplementation((chunk: unknown) => (printed.push(String(chunk)), true));
      expect(await run(['--json', ...args, '--style-guide', 'corporate'])).toBe(0);
      log.mockRestore();
      write.mockRestore();
      const result = JSON.parse(printed.join('\n').trim().split('\n').at(-1)!) as { styleWarnings?: { rule: string; nodeId: string }[] };
      expect(result.styleWarnings?.map((w) => w.rule)).toContain('table-header-contrast');
    }
    fs.rmSync(dir, { recursive: true, force: true });
  });
});
