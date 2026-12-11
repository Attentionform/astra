/**
 * Every error about a template or a style guide names the flag or the parameter that solves it, and the in-memory remedy of new_document names
 * a parameter that new_document has.
 */
import { describe, it, expect } from 'vitest';
import os from 'os';
import path from 'path';
import fs from 'fs';
import { resolveStyleGuide } from '../../packages/engine/src/internal';
import { resolveMcpStyleGuide } from '../../packages/engine/src/tool-layer/tools/compose-document';
import { handleNewDocument } from '../../packages/engine/src/tool-layer/tools/new-document';
import { createMcpSessionStore } from '../../packages/engine/src/tool-layer/lib/session-store';

const caught = (fn: () => unknown): { message: string; remedy?: string; code?: string } => {
  try { fn(); } catch (e) { return e as { message: string; remedy?: string; code?: string }; }
  throw new Error('did not throw');
};

describe('guide errors name the next step', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-guide-err-'));
  it('unknown name, missing file, remote URL and a jail escape each give a remedy that names what to pass', () => {
    const cases: Array<[() => unknown, RegExp]> = [
      [() => resolveStyleGuide('nonesuch'), /corporate|legal|technical|default/],
      [() => resolveStyleGuide(path.join(dir, 'missing.md'), { allowedDir: dir }), /\.md file path|bundled guide name/],
      [() => resolveStyleGuide('https://example.com/g.md'), /download the guide markdown into the workspace/],
      [() => resolveStyleGuide('../outside.md', { allowedDir: dir }), /--allowed-dir <dir>.*MCP client grants a folder as a root/],
    ];
    for (const [fn, expected] of cases) {
      const e = caught(fn);
      expect(`${e.message} ${e.remedy ?? ''}`).toMatch(expected);
    }
  });

  it('a file guide on an in-memory document names allowedDir for compose and outPath for new_document', () => {
    const compose = caught(() => resolveMcpStyleGuide('brand.md'));
    expect(compose.remedy).toMatch(/allowedDir/);
    const own = caught(() => resolveMcpStyleGuide('brand.md', { inMemoryRemedy: 'pass outPath inside the folder' }));
    expect(own.remedy).toMatch(/outPath/);
  });

  it('new_document with a file guide and no outPath says outPath, and no parameter it lacks', async () => {
    const store = createMcpSessionStore();
    const res = await handleNewDocument(store, { template: 'report', styleGuide: 'brand.md' });
    expect(res.ok).toBe(false);
    if (res.ok) return;
    expect(res.remedy).toMatch(/outPath/);
    expect(res.remedy).toMatch(/corporate, legal, technical or default/);
    expect(res.remedy).not.toMatch(/allowedDir/);
  });

  it('an unknown template names the templates to use', async () => {
    const store = createMcpSessionStore();
    const res = await handleNewDocument(store, { template: 'nonesuch' });
    expect(res.ok).toBe(false);
    if (res.ok) return;
    expect(res.remedy).toMatch(/blank\|report\|memo/);
  });
});
