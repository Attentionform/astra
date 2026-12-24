import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describeAllowedFolders, validateSaveTarget } from '../../packages/engine/src/tool-layer/lib/session-store';
import { NEW_DOCUMENT_DESCRIPTION } from '../../packages/engine/src/tool-layer/tools/new-document';
import { mcpError, mcpErrorFrom } from '../../packages/engine/src/tool-layer/lib/mcp/errors';

let work = '';
const saved = process.env.ASTRA_EXTRA_DOC_ROOTS;

beforeEach(() => {
  work = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'allowed-remedy-')));
});
afterEach(() => {
  if (saved === undefined) delete process.env.ASTRA_EXTRA_DOC_ROOTS;
  else process.env.ASTRA_EXTRA_DOC_ROOTS = saved;
  fs.rmSync(work, { recursive: true, force: true });
});

describe('error remedies describe the folders that are really allowed, and nothing else of the host', () => {
  // The assistant is told the folders that the person allowed, so that it can say where it may work. Blind evaluation ISS-24: it must
  // learn nothing else of the host, so a folder in the home folder is written from ~ (see allowed-folders-shown.test.ts).
  it('with a named folder, the text names it, not the system temp folder', () => {
    process.env.ASTRA_EXTRA_DOC_ROOTS = work;
    const text = describeAllowedFolders();
    expect(text).toBe(`inside ${work}`);
  });

  it('with no named folder, the text names the defaults and how to allow another folder', () => {
    delete process.env.ASTRA_EXTRA_DOC_ROOTS;
    const text = describeAllowedFolders();
    expect(text).toMatch(/\.\/documents/);
    expect(text).toMatch(/system temp folder/);
    // An assistant reads this: it can ask, it cannot pass an option to the server.
    expect(text).toMatch(/ask the person who set up ASTra/);
    expect(text).not.toMatch(/--allowed-dir|ASTRA_/);
  });

  it('a hidden-folder refusal gives the true remedy', () => {
    process.env.ASTRA_EXTRA_DOC_ROOTS = work;
    let remedy = '';
    try {
      validateSaveTarget(path.join(work, '.hidden', 'a.docx'));
    } catch (err: unknown) {
      remedy = (err as { remedy?: string }).remedy ?? '';
    }
    expect(remedy).toContain(`inside ${work}`);
    expect(remedy).not.toMatch(/documents\/ or the system temp/);
  });

  it('a remedy names paths inside the allowed folders and redacts every other host path', () => {
    process.env.ASTRA_EXTRA_DOC_ROOTS = work;
    // A recovery backup next to the document is in the client's own folder: the remedy must still say where it is.
    const backup = path.join(work, '.astra-restore-backup-1.docx');
    const shaped = mcpErrorFrom(Object.assign(new Error(`Not found: /srv/other/a.docx`), { remedy: `Restore ${backup}, not /srv/other/a.docx or C:\\Users\\me\\docs.` }), 'E_IO', 'x');
    expect(shaped.message).toBe('Not found: [redacted-path]');
    expect(shaped.remedy).toBe(`Restore ${backup}, not [redacted-path] or [redacted-path].`);
    expect(mcpError('E_SANDBOX', 'm', 'see /home/someone/x').remedy).toBe('see [redacted-path]');
    // A word that only starts like a system folder is not a path.
    expect(mcpError('E_VALIDATION', 'm', 'Use /database names and /optional flags.').remedy).toBe('Use /database names and /optional flags.');
  });

  it('the new_document description states the rule', () => {
    expect(NEW_DOCUMENT_DESCRIPTION).toMatch(/only when it was given none/);
    expect(NEW_DOCUMENT_DESCRIPTION).not.toMatch(/--allowed-dir|ASTRA_/);
  });
});
