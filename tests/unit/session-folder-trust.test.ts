/** `astra session` talks to the background program only through a folder that is this user's own and closed to others. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as net from 'net';
import * as os from 'os';
import * as path from 'path';
import { spawn } from 'child_process';

const CLI = path.resolve('packages/cli/dist/cli.js');
let dir: string;
let asked: string[];
let server: net.Server;

beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-trust-'));
  asked = [];
  server = net.createServer((conn) => conn.on('data', (data) => (asked.push(String(data)), conn.end(`${JSON.stringify({ type: 'ready' })}\n`))));
});

afterEach(async () => {
  await new Promise<void>((done) => server.close(() => done()));
  fs.rmSync(dir, { recursive: true, force: true });
});

/** A folder that looks like a running session's, served by a program that only records what it is sent. */
const planted = async (mode: number, endpoint?: string): Promise<string> => {
  const folder = path.join(dir, 'daemon');
  fs.mkdirSync(folder);
  const socket = endpoint ?? path.join(folder, 'd.sock');
  await new Promise<void>((done) => server.listen(socket, done));
  fs.writeFileSync(path.join(folder, 'state.json'), JSON.stringify({ pid: process.pid, endpoint: socket, token: 'x'.repeat(48) }));
  fs.chmodSync(folder, mode);
  return folder;
};

const status = (folder: string) =>
  new Promise<{ code: number | null; said: string }>((done) => {
    const child = spawn(process.execPath, [CLI, 'session', 'status'], { env: { ...process.env, ASTRA_SESSION_DIR: folder } });
    let said = '';
    child.stdout.on('data', (d) => (said += d));
    child.stderr.on('data', (d) => (said += d));
    child.on('close', (code) => done({ code, said }));
  });

describe.skipIf(process.platform === 'win32')('the session folder', () => {
  it.each([0o777, 0o770, 0o755])('is refused when others can enter it (%o), and nothing is sent', async (mode) => {
    const result = await status(await planted(mode));
    expect(result.code).not.toBe(0);
    expect(result.said).toContain('others can');
    expect(asked).toEqual([]);
  });

  it('is refused when it is a link', async () => {
    const folder = await planted(0o700);
    fs.symlinkSync(folder, path.join(dir, 'link'));
    const result = await status(path.join(dir, 'link'));
    expect(result.code).not.toBe(0);
    expect(asked).toEqual([]);
  });

  it('is not followed to a program outside it', async () => {
    const result = await status(await planted(0o700, path.join(dir, 'elsewhere.sock')));
    expect(asked).toEqual([]);
    expect(result.said).not.toContain('belongs');
  });
});
