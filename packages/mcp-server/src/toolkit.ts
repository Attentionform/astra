/**
 * The 22 tools of the MCP server as a toolkit for a model, with no transport: `createMcpAgentToolkit({ roots })` gives the tool list
 * (`asAnthropicTools()`, `asOpenAITools()`, `definitions`) and `call(name, args)`, which runs the tool in this process and never throws.
 *
 * The tools are those that `astra mcp` serves, with the same descriptions, parameters, answers and errors: the calls go through the same worker
 * that the Python SDK uses, over streams in memory. For a lighter toolkit without history, revert, visual inspection or exact-original recovery,
 * see `createAgentToolkit` in `@attentionform/astra-engine/agent`.
 */
import { existsSync } from 'fs';
import * as path from 'path';
import { PassThrough } from 'stream';
import { redactHostPaths } from '@attentionform/astra-engine/internal';
import { getToolDefinitions, publishedToolSchema } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/schema-dump';
import { runWorker } from './worker';
import { createMcpSessionStore, type McpSessionStore } from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';

export type McpToolProfile = 'read' | 'edit' | 'full';

const READ_TOOLS = ['open_document', 'inspect_document', 'search_content', 'close_document'];
const EDIT_TOOLS = [...READ_TOOLS, 'new_document', 'execute_batch', 'describe_operation', 'validate_document', 'save_document'];
/** The actions of `execute_batch` that the `edit` and `read` profiles allow; `full` allows every action. */
export const MCP_EDIT_ACTIONS = ['insert', 'replace', 'delete', 'style'] as const;
/** Parameters that name a file or folder: a relative value is taken from the first folder that holds it (else the first folder). */
const PATH_KEYS = ['path', 'outPath', 'outputDir', 'allowedDir'] as const;

export interface McpAgentToolkitOptions {
  /** The folders that the model may read from and write to. At least one. */
  roots: string[];
  /** `read` (4 tools), `edit` (9) or `full` (all 22). Default `edit`. */
  profile?: McpToolProfile;
  /** The most documents open at once (default 10). */
  maxDocuments?: number;
  /** The most memory of open documents, in MiB (default 200). */
  maxMemoryMb?: number;
}

export interface McpToolDefinition {
  name: string;
  description: string;
  inputSchema: Record<string, unknown>;
}

export interface McpToolOutcome {
  ok: boolean;
  result?: unknown;
  error?: { code: string; message: string; remedy?: string; details?: unknown; maybeApplied?: boolean };
}

type Line = { type?: string; id?: string; ok?: boolean; result?: unknown; error?: McpToolOutcome['error']; resultPath?: string };

const fail = (code: string, message: string, remedy?: string): McpToolOutcome => ({ ok: false, error: { code, message, ...(remedy ? { remedy } : {}) } });

function isInside(file: string, root: string): boolean {
  const f = path.resolve(file);
  const r = path.resolve(root);
  return f === r || f.startsWith(r.endsWith(path.sep) ? r : r + path.sep);
}

export class McpAgentToolkit {
  readonly profile: McpToolProfile;
  readonly definitions: McpToolDefinition[];
  private readonly roots: string[];
  private readonly store: McpSessionStore;
  private readonly input = new PassThrough();
  private readonly output = new PassThrough();
  private readonly waiting = new Map<string, (line: Line) => void>();
  private readonly finished: Promise<number>;
  private buffer = '';
  private counter = 0;

  constructor(options: McpAgentToolkitOptions) {
    if (!Array.isArray(options.roots) || options.roots.length === 0) {
      throw new Error('createMcpAgentToolkit needs at least one folder in roots. Remedy: pass roots: ["/folder/for/the/documents"].');
    }
    this.roots = options.roots.map((r) => path.resolve(r));
    this.profile = options.profile ?? 'edit';
    if (!['read', 'edit', 'full'].includes(this.profile)) throw new Error('profile must be read, edit or full.');
    const names = this.profile === 'read' ? READ_TOOLS : this.profile === 'edit' ? EDIT_TOOLS : null;
    this.definitions = getToolDefinitions()
      .filter((t) => names === null || names.includes(t.name))
      .map((t) => ({ name: t.name, description: t.description, inputSchema: publishedToolSchema(t) }));
    this.store = createMcpSessionStore({
      ...(options.maxDocuments !== undefined ? { maxDocs: options.maxDocuments } : {}),
      ...(options.maxMemoryMb !== undefined ? { maxBytes: options.maxMemoryMb * 1024 * 1024 } : {}),
    });
    this.output.on('data', (chunk: Buffer) => {
      this.buffer += chunk.toString('utf8');
      let nl: number;
      while ((nl = this.buffer.indexOf('\n')) >= 0) {
        const text = this.buffer.slice(0, nl);
        this.buffer = this.buffer.slice(nl + 1);
        let line: Line;
        try {
          line = JSON.parse(text) as Line;
        } catch {
          continue;
        }
        if (line.type === 'response' && line.id !== undefined) this.waiting.get(String(line.id))?.(line);
      }
    });
    // Every answer comes through the line, however large: nothing is written to a spill file.
    this.finished = runWorker({ input: this.input, output: this.output, store: this.store, extraRoots: this.roots, maxInlineBytes: Number.MAX_SAFE_INTEGER, maxLineBytes: 256 * 1024 * 1024 });
  }

  /** The tools in the form of the Anthropic Messages API. */
  asAnthropicTools(): { name: string; description: string; input_schema: Record<string, unknown> }[] {
    return this.definitions.map((d) => ({ name: d.name, description: d.description, input_schema: d.inputSchema }));
  }

  /** The tools in the form of the OpenAI API (`type: function`). */
  asOpenAITools(): { type: 'function'; function: { name: string; description: string; parameters: Record<string, unknown> } }[] {
    return this.definitions.map((d) => ({ type: 'function', function: { name: d.name, description: d.description, parameters: d.inputSchema } }));
  }

  /** Runs one tool call. It does not throw: a failure is `{ ok: false, error: { code, message, remedy } }`. */
  async call(name: string, rawArgs?: unknown): Promise<McpToolOutcome> {
    if (!this.definitions.some((d) => d.name === name)) {
      return fail('E_VALIDATION', `The tool "${name}" is not available in the ${this.profile} profile.`, `Use one of: ${this.definitions.map((d) => d.name).join(', ')}.`);
    }
    if (rawArgs !== undefined && rawArgs !== null && (typeof rawArgs !== 'object' || Array.isArray(rawArgs))) return fail('E_VALIDATION', 'The arguments must be an object.', 'Send a JSON object.');
    const args: Record<string, unknown> = { ...((rawArgs as Record<string, unknown> | undefined) ?? {}) };
    if (name === 'execute_batch' && this.profile !== 'full' && Array.isArray(args.operations)) {
      const refused = (args.operations as { action?: unknown }[]).find((o) => !(MCP_EDIT_ACTIONS as readonly string[]).includes(String(o?.action)));
      if (refused !== undefined) {
        return fail('E_VALIDATION', `The operation "${String(refused?.action)}" is not available in the ${this.profile} profile.`, `Use ${MCP_EDIT_ACTIONS.join(', ')}, or create the toolkit with profile "full".`);
      }
    }
    for (const key of PATH_KEYS) {
      const value = args[key];
      if (typeof value !== 'string' || value === '') continue;
      if (/[\0\r\n]/.test(value)) return fail('E_SANDBOX', 'The path is not usable (a null byte or a line break).', 'Use a plain file path.');
      const target = path.isAbsolute(value) ? value : this.relativeTarget(value);
      if (!this.roots.some((r) => isInside(target, r))) return fail('E_SANDBOX', 'The path is outside the allowed folders.', 'Use a path relative to the allowed folders, such as report.docx.');
      args[key] = target;
    }
    const id = `t${++this.counter}`;
    const line = await new Promise<Line>((resolve) => {
      this.waiting.set(id, resolve);
      this.input.write(`${JSON.stringify({ id, method: name, params: args })}\n`);
    });
    this.waiting.delete(id);
    return this.publish(line.ok ? { ok: true, result: line.result } : { ok: false, error: line.error ?? { code: 'E_INTERNAL', message: 'The tool failed.' } });
  }

  /** Closes every open document (unsaved edits are dropped) and stops the toolkit. */
  async closeAll(): Promise<void> {
    this.input.end();
    await this.finished;
  }

  private relativeTarget(value: string): string {
    const held = this.roots.map((r) => path.join(r, value)).find((p) => existsSync(p));
    return held ?? path.join(this.roots[0], value);
  }

  /** What the model sees: a path inside the allowed folders relative to them, and in an error every other absolute path hidden. */
  private publish(outcome: McpToolOutcome): McpToolOutcome {
    const roots = [...this.roots].sort((a, b) => b.length - a.length);
    const hide = (text: string): string => {
      let shown = text;
      for (const root of roots) {
        if (shown === root) shown = '.';
        shown = shown.split(root + path.sep).join('');
      }
      return outcome.ok ? shown : redactHostPaths(shown);
    };
    const walk = (value: unknown): unknown => {
      if (typeof value === 'string') return hide(value);
      if (Array.isArray(value)) return value.map(walk);
      if (value !== null && typeof value === 'object') return Object.fromEntries(Object.entries(value as object).map(([k, v]) => [k, walk(v)]));
      return value;
    };
    return walk(outcome) as McpToolOutcome;
  }
}

/** The 22 tools of the MCP server for a model: see `McpAgentToolkit`. */
export function createMcpAgentToolkit(options: McpAgentToolkitOptions): McpAgentToolkit {
  return new McpAgentToolkit(options);
}
