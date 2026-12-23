import { describe, expect, it } from 'vitest';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

/** The licence notices of the standalone program name one Bun release: the program is compiled by that one. */
describe('the Bun that compiles the standalone program', () => {
  const read = (file: string) => fs.readFileSync(path.resolve(file), 'utf8');
  const named = /`bun-v(\d+\.\d+\.\d+)`/.exec(read('packaging/BUN-NOTICES.md'))![1];

  it('is the one that the release workflow installs', () => {
    expect(/bun-version: '([^']+)'/.exec(read('.github/workflows/standalone.yml'))![1]).toBe(named);
  });

  it.skipIf(process.platform === 'win32')('refuses another one, before anything is built', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-bun-'));
    try {
      fs.writeFileSync(path.join(dir, 'bun'), '#!/bin/sh\necho 0.0.1\n', { mode: 0o755 });
      const env = { ...process.env, PATH: `${dir}:${process.env.PATH}`, ASTRA_ALLOW_OTHER_BUN: '' };
      const r = spawnSync(process.execPath, ['scripts/build-standalone.mjs', '--out', path.join(dir, 'astra')], { env, encoding: 'utf8' });
      expect(r.status).toBe(1);
      expect(r.stderr).toContain(`bun ${named}`);
      expect(r.stderr).toContain('0.0.1');
      expect(fs.existsSync(path.join(dir, 'astra.notices.txt'))).toBe(false);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }, 120_000);
});
