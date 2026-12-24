/** `astra serve --http`: the command starts the server with its limits, needs a token, and stops cleanly (row 50). */
import { describe, it, expect } from 'vitest';
import { spawn, spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { runServe } from '../src/cli/serve-cmd';

const CLI_JS = path.resolve(__dirname, '../dist/cli.js');
const TOKEN = 'cli-serve-token-0123456789abcdef-xyz';
const run = (args: string[], env: NodeJS.ProcessEnv = {}) => {
  const res = spawnSync(process.execPath, [CLI_JS, ...args], { encoding: 'utf8', env: { ...process.env, ASTRA_SERVER_TOKEN: '', ...env }, timeout: 30_000 });
  return { status: res.status ?? 99, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};

describe('astra serve', () => {
  it('needs --http and a token of at least 24 characters, and says how to get one', () => {
    expect(run(['serve']).status).toBe(2);
    const none = run(['serve', '--http']);
    expect(none.status).toBe(2);
    expect(none.stderr).toContain('token');
    expect(none.stderr).toContain('openssl rand');
    expect(run(['serve', '--http'], { ASTRA_SERVER_TOKEN: 'short' }).status).toBe(2);
    expect(run(['serve', '--http', '--nope'], { ASTRA_SERVER_TOKEN: TOKEN }).status).toBe(2);
    expect(run(['serve', '--http', '--port'], { ASTRA_SERVER_TOKEN: TOKEN }).status).toBe(2);
  });

  it('has help that names the licence boundary and the token rule', () => {
    const help = run(['serve', '--help']);
    expect(help.status).toBe(0);
    expect(help.stdout).toContain('competing offering');
    expect(help.stdout).toContain('never taken from an option');
  });

  it('serves with the token from a file, refuses a client without it, and stops with exit 0 on SIGTERM', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-serve-'));
    try {
      const tokenFile = path.join(dir, 'token');
      fs.writeFileSync(tokenFile, `${TOKEN}\n`, { mode: 0o600 });
      const child = spawn(process.execPath, [CLI_JS, 'serve', '--http', '--port', '0', '--token-file', tokenFile, '--work-dir', path.join(dir, 'work')], { stdio: ['ignore', 'ignore', 'pipe'], env: process.env });
      let stderr = '';
      const port = await new Promise<number>((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error(`no listening line: ${stderr}`)), 20_000);
        child.stderr.on('data', (d: Buffer) => {
          stderr += d.toString('utf8');
          const m = /serving http:\/\/127\.0\.0\.1:(\d+)/.exec(stderr);
          if (m) { clearTimeout(timer); resolve(Number(m[1])); }
        });
        child.on('exit', (code) => reject(new Error(`exited ${code}: ${stderr}`)));
      });
      expect(stderr).not.toContain(TOKEN);
      expect((await fetch(`http://127.0.0.1:${port}/healthz`)).status).toBe(200);
      expect((await fetch(`http://127.0.0.1:${port}/v1/tools`)).status).toBe(401);
      expect((await fetch(`http://127.0.0.1:${port}/v1/tools`, { headers: { Authorization: `Bearer ${TOKEN}` } })).status).toBe(200);
      const code = await new Promise<number | null>((resolve) => { child.on('exit', (c) => resolve(c)); child.kill('SIGTERM'); });
      expect(code).toBe(0);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  // Blind evaluation ISS-05: the Docker health check reads ASTRA_PORT, so the server must listen where it says.
  it('listens on ASTRA_PORT when --port is not given', async () => {
    const net = await import('node:net');
    const free = await new Promise<number>((resolve) => {
      const probe = net.createServer().listen(0, '127.0.0.1', () => {
        const { port } = probe.address() as { port: number };
        probe.close(() => resolve(port));
      });
    });
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-port-'));
    try {
      const child = spawn(process.execPath, [CLI_JS, 'serve', '--http', '--work-dir', path.join(dir, 'work')], { stdio: ['ignore', 'ignore', 'pipe'], env: { ...process.env, ASTRA_SERVER_TOKEN: TOKEN, ASTRA_PORT: String(free) } });
      let stderr = '';
      const port = await new Promise<number>((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error(`no listening line: ${stderr}`)), 20_000);
        child.stderr.on('data', (d: Buffer) => {
          stderr += d.toString('utf8');
          const m = /serving http:\/\/127\.0\.0\.1:(\d+)/.exec(stderr);
          if (m) { clearTimeout(timer); resolve(Number(m[1])); }
        });
        child.on('exit', (code) => reject(new Error(`exited ${code}: ${stderr}`)));
      });
      expect(port).toBe(free);
      expect((await fetch(`http://127.0.0.1:${free}/healthz`)).status).toBe(200);
      await new Promise<void>((resolve) => { child.on('exit', () => resolve()); child.kill('SIGTERM'); });
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  it('refuses weak or blank tokens, and zero or non-whole limits', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-cli-sec-'));
    const origToken = process.env.ASTRA_SERVER_TOKEN;
    const origError = console.error;
    const capture = async (args: string[], envToken?: string) => {
      if (envToken === undefined) delete process.env.ASTRA_SERVER_TOKEN;
      else process.env.ASTRA_SERVER_TOKEN = envToken;
      let err = '';
      console.error = (...parts: unknown[]) => { err += `${parts.map(String).join(' ')}\n`; };
      try {
        const code = await runServe(args);
        return { code, err };
      } finally {
        console.error = origError;
      }
    };
    try {
      expect((await capture(['serve', '--http'], ' '.repeat(30))).code).toBe(2);
      expect((await capture(['serve', '--http'], 'a'.repeat(30))).code).toBe(2);

      for (const bad of [
        ['--max-upload-mb', '0'],
        ['--max-sessions', '0'],
        ['--max-concurrent', '0'],
        ['--timeout-ms', '0'],
        ['--session-idle-ms', '0'],
        ['--max-sessions', '1.5'],
        ['--port', '70000'],
      ]) {
        const res = await capture(['serve', '--http', ...bad], TOKEN);
        expect(res.code, bad.join(' ')).toBe(2);
      }
    } finally {
      if (origToken === undefined) delete process.env.ASTRA_SERVER_TOKEN;
      else process.env.ASTRA_SERVER_TOKEN = origToken;
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }, 30_000);
});

describe('astra serve --http, what it says at the start', () => {
  it('warns about a page that may call it, and takes a second token file', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-serve-second-'));
    const [first, second] = ['first', 'second'].map((name) => path.join(dir, name));
    fs.writeFileSync(first, 'first-token-0123456789abcdef-0123456789', { mode: 0o600 });
    fs.writeFileSync(second, 'second-token-0123456789abcdef-012345678', { mode: 0o600 });
    const child = spawn(process.execPath, [CLI_JS, 'serve', '--http', '--port', '0', '--token-file', first, '--second-token-file', second, '--cors-origin', 'https://app.example'], { stdio: ['ignore', 'ignore', 'pipe'], env: process.env });
    try {
      let said = '';
      const port = await new Promise<string>((resolve, reject) => {
        child.stderr!.on('data', (chunk) => {
          said += String(chunk);
          const found = /serving http:\/\/127\.0\.0\.1:(\d+)/.exec(said);
          if (found) resolve(found[1]!);
        });
        child.once('exit', () => reject(new Error(said)));
      });
      expect(said).toMatch(/warning: pages of https:\/\/app\.example/);
      const r = await fetch(`http://127.0.0.1:${port}/v1/tools`, { headers: { Authorization: 'Bearer second-token-0123456789abcdef-012345678' } });
      expect(r.status).toBe(200);
    } finally {
      child.kill();
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);
});
