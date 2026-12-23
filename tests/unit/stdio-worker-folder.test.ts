/** The worker refuses a folder that does not exist, as every other command that takes `--allowed-dir` does. */
import { describe, it, expect } from 'vitest';
import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';

describe('astra --stdio-worker --allowed-dir', () => {
  it('stops for a folder that is not there', () => {
    const run = spawnSync(process.execPath, [resolve('packages/cli/dist/cli.js'), '--stdio-worker', '--allowed-dir', '/does/not/exist'], { input: '', encoding: 'utf8', timeout: 30000 });
    expect(run.status).toBe(2);
    expect(run.stderr).toContain('/does/not/exist');
  });
});
