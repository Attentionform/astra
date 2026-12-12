/** `astra ... | head` closes the pipe before the command has said everything. The command still does its work and ends without a crash report. */
import { describe, it, expect } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const CLI = path.resolve(__dirname, '../dist/cli.js');

describe('a reader that closes the pipe early', () => {
  it('leaves no crash report, and the command finishes its work', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-pipe-'));
    const file = path.join(dir, 'a.docx');
    // What Node does when the reader of a pipe is gone: each write fails later, as an 'error' event of the stream.
    const closed = path.join(dir, 'closed-pipe.js');
    fs.writeFileSync(closed, `process.stdout.write = () => { setImmediate(() => process.stdout.emit('error', Object.assign(new Error('write EPIPE'), { code: 'EPIPE' }))); return true; };\n`);
    const run = spawnSync(process.execPath, ['-r', closed, CLI, 'create', file, '--template', 'report'], { encoding: 'utf8' });
    expect(run.stderr).not.toMatch(/EPIPE/);
    expect(run.status).toBe(0);
    expect(spawnSync(process.execPath, [CLI, 'validate', file], { encoding: 'utf8' }).status).toBe(0);
    fs.rmSync(dir, { recursive: true, force: true });
  });
});
