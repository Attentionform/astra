/**
 * Drives the built command line and the built MCP server the way a person or an agent does: it finds content by
 * reading and searching, never by assumed ids, and it checks results in the saved file.
 *
 * Needs `npm run build:packages`. `ASTRA_CLI` and `ASTRA_MCP` point the scenarios at other builds (a binary).
 */
import { execFile } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync, mkdirSync, copyFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { AssertionError } from 'node:assert';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import AdmZip from 'adm-zip';
import { it } from 'vitest';

const ROOT = resolve(__dirname, '..', '..');
const CLI = process.env.ASTRA_CLI ?? join(ROOT, 'packages', 'cli', 'dist', 'cli.js');
const MCP = process.env.ASTRA_MCP ?? join(ROOT, 'packages', 'mcp-server', 'dist', 'index.js');
const command = (entry: string): [string, string[]] => (entry.endsWith('.js') ? [process.execPath, [entry]] : [entry, []]);

export interface CliResult { code: number; stdout: string; stderr: string; json: any } // eslint-disable-line @typescript-eslint/no-explicit-any
export type Operation = Record<string, unknown>;

export class Workspace {
  readonly dir = mkdtempSync(join(tmpdir(), 'astra-e2e-'));

  path(name: string): string {
    return join(this.dir, name);
  }

  write(name: string, data: string | Buffer): string {
    writeFileSync(this.path(name), data);
    return this.path(name);
  }

  read(name: string): Buffer {
    return readFileSync(this.path(name));
  }

  /** Keeps a copy of a produced document for review; CI uploads this folder. */
  keep(scenario: string, name: string): void {
    const target = process.env.ASTRA_E2E_ARTIFACTS;
    if (!target) return;
    mkdirSync(join(target, scenario), { recursive: true });
    copyFileSync(this.path(name), join(target, scenario, name));
  }

  dispose(): void {
    rmSync(this.dir, { recursive: true, force: true });
  }

  cli(args: string[], timeout = 90_000): Promise<CliResult> {
    const [file, prefix] = command(CLI);
    return new Promise((done) => {
      execFile(file, [...prefix, '--json', ...args], { cwd: this.dir, timeout, maxBuffer: 64 * 1024 * 1024 }, (error, stdout, stderr) => {
        const killed = Boolean(error && (error as { killed?: boolean }).killed);
        const code = killed ? -1 : error ? Number((error as { code?: number }).code ?? 1) : 0;
        let json: unknown = null;
        for (const text of [stdout, stderr]) {
          try {
            json = JSON.parse(text.trim().split('\n').pop() ?? '');
            break;
          } catch {
            /* not JSON on this stream */
          }
        }
        done({ code, stdout, stderr, json });
      });
    });
  }

  /** A command that must succeed; the failure message carries what the user would have seen. */
  async ok(args: string[]): Promise<CliResult> {
    const result = await this.cli(args);
    if (result.code !== 0) throw new Error(`astra ${args.join(' ')} exited ${result.code}\n${result.stdout}\n${result.stderr}`);
    return result;
  }

  async batch(docx: string, operations: Operation[], extra: string[] = []): Promise<CliResult> {
    const ops = this.write('ops.json', JSON.stringify(operations));
    return this.ok(['batch', docx, ops, '--force', ...extra]);
  }

  /** The id of the one paragraph or table that contains `needle`, found the way a user finds it. */
  async find(docx: string, needle: string): Promise<string> {
    const { json } = await this.ok(['search', docx, needle]);
    if (json.matches.length !== 1) throw new Error(`"${needle}" matched ${json.matches.length} places, expected 1: ${JSON.stringify(json.matches)}`);
    return json.matches[0].id;
  }
}

export class Agent {
  private constructor(private readonly client: Client) {}

  static async start(dir: string): Promise<Agent> {
    const [file, prefix] = command(MCP);
    const client = new Client({ name: 'astra-e2e', version: '1' });
    await client.connect(new StdioClientTransport({ command: file, args: [...prefix, '--allowed-dir', dir], cwd: dir, env: process.env as Record<string, string>, stderr: 'ignore' }));
    return new Agent(client);
  }

  async call(name: string, args: Record<string, unknown>): Promise<{ failed: boolean; text: string; data: any }> { // eslint-disable-line @typescript-eslint/no-explicit-any
    const result = (await this.client.callTool({ name, arguments: args }, undefined, { timeout: 120_000 })) as {
      isError?: boolean;
      content: Array<{ type: string; text?: string }>;
    };
    const text = result.content.map((c) => c.text ?? '').join('\n');
    let data: any = null; // eslint-disable-line @typescript-eslint/no-explicit-any
    try {
      data = JSON.parse(result.content[0]?.text ?? '');
    } catch {
      /* plain text reply */
    }
    return { failed: Boolean(result.isError) || data?.ok === false, text, data };
  }

  async ok(name: string, args: Record<string, unknown>): Promise<any> { // eslint-disable-line @typescript-eslint/no-explicit-any
    const reply = await this.call(name, args);
    if (reply.failed) throw new Error(`${name} failed: ${reply.text.slice(0, 1500)}`);
    return reply.data ?? reply.text;
  }

  close(): Promise<void> {
    return this.client.close();
  }
}

/** Text of every paragraph in a part, with tabs and breaks shown, deleted text left out. */
export function paragraphs(docx: Buffer, part = 'word/document.xml'): string[] {
  const xml = new AdmZip(docx).readAsText(part);
  return [...xml.matchAll(/<w:p(?: [^>]*)?\/>|<w:p(?: [^>]*)?>.*?<\/w:p>/gs)].map((p) =>
    [...p[0].replace(/<w:pPr>.*?<\/w:pPr>/s, '').matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/g)]
      .map((m) => (m[2] ? (m[2] === 'tab' ? '\t' : '\n') : m[1]))
      .join('')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&'),
  );
}

/**
 * A check that fails today because of a known defect. It passes while the assertion still fails and turns red as
 * soon as the defect is fixed, so the marker cannot be forgotten. `row` is the row in the issue report.
 */
export function knownDefect(row: number, name: string, check: () => Promise<void> | void, timeout?: number): void {
  it(
    `${name} [known defect, report row ${row}]`,
    async () => {
      try {
        await check();
      } catch (error) {
        if (error instanceof AssertionError || (error as Error).name === 'AssertionError') {
          // Shows why each marked check still fails, so a wrong reason does not hide behind the marker.
          if (process.env.ASTRA_E2E_SHOW_DEFECTS) process.stdout.write(`row ${row}: ${(error as Error).message.slice(0, 260)}\n`);
          return;
        }
        throw error;
      }
      throw new Error(`Report row ${row} now behaves correctly: turn this knownDefect() into a normal it().`);
    },
    timeout,
  );
}
