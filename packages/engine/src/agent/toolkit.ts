/**
 * Tools for an AI agent that edits Word files, with no transport: the host passes the tool list to a model (OpenAI, Anthropic, Vercel AI SDK,
 * LangGraph, or a loop of its own) and sends each tool call to `call`.
 *
 * The tools are the 22 tools of the MCP server, with the same descriptions, parameters, answers and errors: this toolkit runs the one tool layer
 * that `astra mcp`, the stdio worker and the Python SDK run too, in this process. Three profiles give three sizes of tool list: `read` (open,
 * inspect, search, close), `edit` (adds create, edit with the four common operations, describe, validate and save) and `full` (every tool and every
 * operation: history, revert, redo, the exact original, visual inspection, export, import and the rest). A path from the model goes through the folders
 * named in `roots`, and the model never sees where they are.
 */
import { networkRefusal } from '../tool-layer/lib/mcp/errors';
import * as fs from 'node:fs';
import * as path from 'node:path';
import { AstraError, Document } from '../api/document';
import { redactHostPaths } from '../sandbox/paths';
import { withOnlyRoots } from '../sandbox/extra-roots';
import { isFileGuideRef } from '../style-guide/parser';
import { isTemplateFileRef } from '../templates/custom-template';
import { isMarkdownTemplateRef } from '../compose/markdown-template-file';
import { createMcpSessionStore, type McpSessionStore } from '../tool-layer/lib/session-store';
import { getToolDefinitions, publishedToolSchema } from '../tool-layer/lib/mcp/schema-dump';
import { toolTable, describeValidationFailure, toolErrorBody, type Tool } from '../tool-layer/tool-table';

export type ToolProfile = 'read' | 'edit' | 'full';

export interface AgentToolkitOptions {
  /** The folders that tool calls may read and write. Without roots the tools that take a path are not offered; `adopt` still gives the agent documents. */
  roots?: string[];
  /** The size of the tool list. The default is `edit`. */
  profile?: ToolProfile;
  /** The author of tracked changes and comments that an operation does not name. */
  author?: string;
  /** The most documents open at once. The default is 8. */
  maxSessions?: number;
  /** The most memory that open documents may use, in MiB. The default is 200. */
  maxMemoryMb?: number;
  /** Open documents that hold macros, keeping them as they are. The default is to refuse them. */
  allowMacros?: boolean;
}

export interface ToolDefinition {
  name: string;
  description: string;
  /** JSON Schema (draft 7) of the arguments. */
  inputSchema: Record<string, unknown>;
}

export type ToolOutcome =
  | { ok: true; result: unknown }
  | { ok: false; error: { code: string; message: string; remedy?: string; details?: unknown; maybeApplied?: boolean } };

/** The actions of `execute_batch` (and of `describe_operation`) that the `read` and `edit` profiles allow; `full` allows every action. */
export const EDIT_ACTIONS = ['insert', 'replace', 'delete', 'style'] as const;

/**
 * The tool names of each profile, and the order they are listed in. `read` and `edit` are the same lists as the Python `AgentTools`
 * (`tests/parity/agent-tools.json`); `full` is every tool.
 */
const READ_TOOLS = ['open_document', 'inspect_document', 'search_content', 'close_document'] as const;
const EDIT_TOOLS = [...READ_TOOLS, 'new_document', 'execute_batch', 'describe_operation', 'validate_document', 'save_document'] as const;
const PROFILES: Record<ToolProfile, readonly string[] | null> = { read: READ_TOOLS, edit: EDIT_TOOLS, full: null };

/** Parameters that name a file or folder: a relative value is taken from the first folder that holds it (else the first folder). */
const PATH_KEYS = ['path', 'outPath', 'outputDir', 'allowedDir'] as const;
/** The tools that read or write a file of the host: not offered when the toolkit has no folders. */
const PATH_TOOLS = ['open_document', 'save_document', 'import_document', 'export_original_document'];
/** What a tool says about itself when there are no folders: it names no path, and PDF (which is written to a file) is not offered. */
const NO_PATH_DESCRIPTIONS: Record<string, string> = {
  new_document:
    'Create a new document from a template (blank, report, memo and others) with an optional page {size, orientation, margins}. It is kept in memory. Returns a sessionId. Add content with compose_document.',
  export_document: 'Return the document as Markdown or HTML text in content. view original shows the text without the tracked changes.',
};
const NO_PATH_DESCRIPTIONS_MORE: Record<string, string> = {
  visual_inspect:
    'See the layout of the document: a 2D telemetry (ASCII wireframe, page breakdown, defects). It shows the live state, including unsaved edits. Returns {ok:true,sessionId,revision,dirty,telemetry}. Page images are files, so they are not offered here.',
};
/** Fields that name a folder or write a file, for the tools that otherwise stay: dropped from what the model sees when there are no folders. */
const NO_PATH_FIELDS_BY_TOOL: Record<string, readonly string[]> = {
  visual_inspect: ['outputDir', 'withVisual', 'pages', 'format', 'jpegQuality', 'dpi', 'renderer', 'pdfToImage', 'allowNetworkReferences', 'showMarkup'],
  compose_document: ['allowedDir'],
  execute_batch: ['allowedDir'],
};
const NO_PATH_DROPPED = ['outPath', 'imageMode', 'assetPrefix', 'tagged_pdf', 'tagged', 'strict', 'renderer', 'allowNetworkReferences', 'showMarkup', 'requireVerifiedToc', 'force'];

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
const fail = (code: string, message: string, remedy?: string): ToolOutcome => ({ ok: false, error: { code, message, ...(remedy ? { remedy } : {}) } });

/** A tool as a model sees it when the toolkit has no folders: no `outPath`, and no PDF. */
function withoutPaths(definition: ToolDefinition): ToolDefinition {
  const dropped = NO_PATH_DESCRIPTIONS[definition.name] !== undefined ? NO_PATH_DROPPED : NO_PATH_FIELDS_BY_TOOL[definition.name];
  if (dropped === undefined) return definition;
  let description = NO_PATH_DESCRIPTIONS[definition.name] ?? NO_PATH_DESCRIPTIONS_MORE[definition.name] ?? definition.description;
  // An image of a Markdown document comes from a file in a folder, and there is none: only a data URL works.
  if (definition.name === 'compose_document') description = description.replace(/read from allowedDir \([^)]*\)/, '(a data URL; a file path or a remote URL fails)');
  const schema = definition.inputSchema as { properties?: Record<string, unknown>; required?: string[] };
  const properties: Record<string, unknown> = Object.fromEntries(Object.entries(schema.properties ?? {}).filter(([key]) => !dropped.includes(key)));
  if (definition.name === 'export_document') properties['format'] = { type: 'string', enum: ['html', 'markdown', 'md'], description: 'Target format: "html", "markdown" or "md".' };
  const required = (schema.required ?? []).filter((key) => key in properties);
  return { ...definition, description, inputSchema: { ...schema, properties, required } };
}

function isInside(file: string, root: string): boolean {
  const f = path.resolve(file);
  const r = path.resolve(root);
  return f === r || f.startsWith(r.endsWith(path.sep) ? r : r + path.sep);
}

export class AgentToolkit {
  private readonly store: McpSessionStore;
  private readonly tools: Record<string, Tool> = toolTable();
  private readonly profile: ToolProfile;
  private readonly roots: string[];
  private readonly options: AgentToolkitOptions;
  private readonly offered: ToolDefinition[];
  /** The `Document` of each session that the host adopted or asked for: the same object each time. */
  private readonly views = new Map<string, Document>();
  /** The calls of one session run one after the other, in the order they came; calls for different sessions run together. */
  private readonly tails = new Map<string, Promise<unknown>>();

  constructor(options: AgentToolkitOptions = {}) {
    this.options = options;
    this.profile = options.profile ?? 'edit';
    if (!(this.profile in PROFILES)) throw new AstraError('E_VALIDATION', `Unknown profile "${String(this.profile)}".`, 'Use read, edit or full.');
    this.roots = (options.roots ?? []).map((r) => path.resolve(r));
    const names = PROFILES[this.profile];
    const only = this.profile === 'full' ? undefined : EDIT_ACTIONS;
    const all = getToolDefinitions().map((t): ToolDefinition => ({ name: t.name, description: t.description, inputSchema: publishedToolSchema(t, only) }));
    const byName = new Map(all.map((d) => [d.name, d]));
    const listed = names === null ? all : names.map((n) => byName.get(n)).filter((d): d is ToolDefinition => d !== undefined);
    this.offered = this.roots.length > 0 ? listed : listed.filter((d) => !PATH_TOOLS.includes(d.name)).map(withoutPaths);
    this.store = createMcpSessionStore({
      maxDocs: options.maxSessions ?? 8,
      ...(options.maxMemoryMb !== undefined ? { maxBytes: options.maxMemoryMb * 1024 * 1024 } : {}),
    });
  }

  /** The tools for the profile, with JSON Schema for the arguments. The tools that name a file are left out when there are no roots. */
  get definitions(): ToolDefinition[] {
    return this.offered;
  }

  /** The tools as Anthropic Messages API `tools`. */
  asAnthropicTools(): { name: string; description: string; input_schema: Record<string, unknown> }[] {
    return this.definitions.map((d) => ({ name: d.name, description: d.description, input_schema: d.inputSchema }));
  }

  /** The tools as OpenAI Chat Completions `tools`. */
  asOpenAITools(): { type: 'function'; function: { name: string; description: string; parameters: Record<string, unknown> } }[] {
    return this.definitions.map((d) => ({ type: 'function', function: { name: d.name, description: d.description, parameters: d.inputSchema } }));
  }

  /**
   * Puts a document that the host opened into the session list, so that the agent can use it. Returns its sessionId. The agent and the host edit
   * the same document: what the tools change is seen by `doc.read()`, `doc.save()` and `doc.isDirty`, and the other way round.
   */
  adopt(doc: Document): string {
    try {
      const handle = this.store.adoptDocument(doc.sessionParts());
      this.views.set(handle.sessionId, doc);
      return handle.sessionId;
    } catch (err) {
      const code = isRecord(err) && typeof err['code'] === 'string' ? err['code'] : 'E_QUOTA';
      const remedy = isRecord(err) && typeof err['remedy'] === 'string' ? err['remedy'] : 'Close a document with close_document first.';
      throw new AstraError(code as ConstructorParameters<typeof AstraError>[0], err instanceof Error ? err.message : String(err), remedy);
    }
  }

  /** The document behind a sessionId (one that a tool opened, or that `adopt` took), for the host to read or save. `undefined` when there is none. */
  document(sessionId: string): Document | undefined {
    if (!this.store.has(sessionId)) {
      this.views.delete(sessionId);
      return undefined;
    }
    const held = this.views.get(sessionId);
    if (held) return held;
    const handle = this.store.get(sessionId);
    const view = Document.fromSessionParts({
      parser: handle.parser,
      ast: handle.ast,
      engine: handle.engine,
      state: sessionState(handle),
      filePath: path.isAbsolute(handle.filePath) ? handle.filePath : null,
      originalBytes: null,
    });
    this.views.set(sessionId, view);
    return view;
  }

  /** Closes every open document. Unsaved edits are dropped. */
  async closeAll(): Promise<void> {
    await Promise.allSettled([...this.tails.values()]);
    this.store.clear();
    this.views.clear();
  }

  /** Runs one tool call. It does not throw: a failure is `{ ok: false, error }` with a code and a remedy that the model can act on. */
  async call(name: string, rawArgs?: unknown): Promise<ToolOutcome> {
    if (!this.offered.some((d) => d.name === name)) {
      const why = this.roots.length === 0 && PATH_TOOLS.includes(name) ? 'in a toolkit with no folders (roots=[]): it works on files' : `in the ${this.profile} profile`;
      return fail('E_VALIDATION', `The tool "${name}" is not available ${why}.`, `Use one of: ${this.offered.map((d) => d.name).join(', ')}.`);
    }
    if (rawArgs !== undefined && rawArgs !== null && !isRecord(rawArgs)) return fail('E_VALIDATION', 'The arguments must be an object.', 'Send a JSON object.');
    const args: Record<string, unknown> = { ...((rawArgs as Record<string, unknown> | undefined | null) ?? {}) };
    // An action that this profile does not offer gets a plain answer that names the way to it, not the schema's list of options.
    if (this.profile !== 'full') {
      const asked = name === 'describe_operation' ? [args['action']] : name === 'execute_batch' && Array.isArray(args['operations']) ? (args['operations'] as { action?: unknown }[]).map((o) => o?.action) : [];
      const refused = asked.find((a) => typeof a === 'string' && !(EDIT_ACTIONS as readonly string[]).includes(a));
      if (refused !== undefined) {
        return fail('E_VALIDATION', `The operation "${String(refused)}" is not available in the ${this.profile} profile.`, `Use ${EDIT_ACTIONS.join(', ')}, or create the toolkit with profile "full".`);
      }
    }
    const network = networkRefusal(args);
    if (network) return this.publish(fail(network.code, network.message, network.remedy));
    const refusedPath = this.resolvePaths(args);
    if (refusedPath) return this.publish(refusedPath);
    if (name === 'visual_inspect' && args['withVisual'] === true) {
      if (this.roots.length === 0) {
        return this.publish(fail('E_SANDBOX', 'Page images are written to files, and this toolkit has no folders.', 'Ask for the layout without withVisual; the host program reads page images with Document.visualInspect().'));
      }
      // Images go inside the first folder, where the model can read them and the result shows a path that works; not into a temporary folder.
      if (args['outputDir'] === undefined) args['outputDir'] = path.join(this.roots[0], '.astra', 'pages');
    }
    if (name === 'open_document' && this.options.allowMacros === true && args['allowMacros'] === undefined && args['stripMacros'] === undefined) args['allowMacros'] = true;
    if ((name === 'open_document' || name === 'new_document') && this.options.author !== undefined && args['author'] === undefined) args['author'] = this.options.author;
    const tool = this.tools[name];
    const parsed = tool.schema.safeParse(args);
    if (!parsed.success) {
      const why = describeValidationFailure(name, parsed.error.issues, args);
      return this.publish(fail('E_VALIDATION', why.message, why.remedy));
    }
    const params = parsed.data as Record<string, unknown>;
    const sessionKey = typeof params['sessionId'] === 'string' ? params['sessionId'] : null;
    const run = async (): Promise<ToolOutcome> => {
      try {
        // The host's folders and no other: with none named, no file of the host is within reach.
        const raw = await withOnlyRoots(this.roots, path.delimiter, () => tool.handler(this.store, params));
        this.syncView(sessionKey);
        if (isRecord(raw) && raw['ok'] === false) return { ok: false, error: toolErrorBody(raw) };
        if (name === 'close_document' && sessionKey !== null) this.views.delete(sessionKey);
        return { ok: true, result: raw };
      } catch (err) {
        return fail('E_INTERNAL', err instanceof Error ? err.message.split('\n')[0] : String(err));
      }
    };
    const previous = sessionKey === null ? Promise.resolve() : (this.tails.get(sessionKey) ?? Promise.resolve());
    const mine = previous.then(run, run);
    if (sessionKey !== null) {
      this.tails.set(sessionKey, mine);
      void mine.then(() => {
        if (this.tails.get(sessionKey) === mine) this.tails.delete(sessionKey);
      });
    }
    return this.publish(await mine);
  }

  /** A tool may have replaced the content of the session (a restore of the original): the `Document` that the host holds for it takes the new parts. */
  private syncView(sessionKey: string | null): void {
    const view = sessionKey === null ? undefined : this.views.get(sessionKey);
    if (!view || sessionKey === null || !this.store.has(sessionKey)) return;
    const handle = this.store.get(sessionKey);
    if (view.parser !== handle.parser || view.ast !== handle.ast) view.sessionParts().rebind({ parser: handle.parser, ast: handle.ast, engine: handle.engine });
  }

  /** Puts the path parameters in `args` inside the roots. Returns the refusal when one is not usable or outside them. */
  private resolvePaths(args: Record<string, unknown>): ToolOutcome | null {
    const keys: string[] = [...PATH_KEYS];
    // `template` and `styleGuide` are a built-in name or a file; only a file is a path.
    const template = args['template'];
    if (typeof template === 'string' && (isTemplateFileRef(template) || isMarkdownTemplateRef(template))) keys.push('template');
    const guide = args['styleGuide'];
    if (typeof guide === 'string' && isFileGuideRef(guide.trim())) keys.push('styleGuide');
    for (const key of keys) {
      const value = args[key];
      if (typeof value !== 'string' || value === '') continue;
      if (this.roots.length === 0) return fail('E_SANDBOX', 'This toolkit has no folders to read or write files in.', 'The host gives the agent documents with adopt(), and reads them back with document().');
      if (/[\0\r\n]/.test(value)) return fail('E_SANDBOX', 'The path is not usable (a null byte or a line break).', 'Use a plain file path.');
      const target = path.isAbsolute(value) ? value : (this.roots.map((r) => path.join(r, value)).find((p) => fs.existsSync(p)) ?? path.join(this.roots[0], value));
      if (!this.roots.some((r) => isInside(target, r))) return fail('E_SANDBOX', 'The path is outside the allowed folders.', 'Use a path relative to the allowed folders, such as report.docx.');
      args[key] = target;
    }
    return null;
  }

  /** What the model sees: a path inside the allowed folders relative to them, and in an error every other absolute path hidden. */
  private publish(outcome: ToolOutcome): ToolOutcome {
    const roots = [...this.roots].sort((a, b) => b.length - a.length);
    const hide = (text: string): string => {
      let shown = text;
      for (const root of roots) {
        if (shown === root) shown = '.';
        shown = shown.split(root + path.sep).join('');
        // Also where a warning names the folder itself, in brackets or at the end of a sentence.
        shown = shown.replace(new RegExp(`${root.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\w.-])`, 'g'), '.');
      }
      return outcome.ok ? shown : redactHostPaths(shown);
    };
    const walk = (value: unknown): unknown => {
      if (typeof value === 'string') return hide(value);
      if (Array.isArray(value)) return value.map(walk);
      // A date and the like says itself as JSON says it; taken apart by its keys it would be empty.
      if (typeof (value as { toJSON?: unknown } | null)?.toJSON === 'function') return walk((value as { toJSON(): unknown }).toJSON());
      if (value !== null && typeof value === 'object') return Object.fromEntries(Object.entries(value as object).map(([k, v]) => [k, walk(v)]));
      return value;
    };
    return walk(outcome) as ToolOutcome;
  }
}

/** The edit counters, the file and the last bytes written of a session, as an object that a `Document` over the session can share. */
function sessionState(handle: { revision: number; savedRevision: number; filePath: string; lastWrittenSha256?: string }): { revision: number; savedRevision: number; filePath: string | null; lastWrittenSha256?: string } {
  return {
    get revision(): number { return handle.revision; },
    set revision(value: number) { handle.revision = value; },
    get savedRevision(): number { return handle.savedRevision; },
    set savedRevision(value: number) { handle.savedRevision = value; },
    get filePath(): string | null { return path.isAbsolute(handle.filePath) ? handle.filePath : null; },
    set filePath(value: string | null) { handle.filePath = value ?? 'memory.docx'; },
    get lastWrittenSha256(): string | undefined { return handle.lastWrittenSha256; },
    set lastWrittenSha256(value: string | undefined) { handle.lastWrittenSha256 = value; },
  };
}

export function createAgentToolkit(options: AgentToolkitOptions = {}): AgentToolkit {
  return new AgentToolkit(options);
}
