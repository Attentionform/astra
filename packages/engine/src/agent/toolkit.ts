/**
 * Tools for an AI agent that edits Word files, with no transport: the host passes the tool list to a model (OpenAI, Anthropic, Vercel AI SDK,
 * LangGraph, or a loop of its own) and sends each tool call to `call`. The tools work on `Document`s that the toolkit keeps by session id.
 *
 * Three profiles give three sizes of tool list: `read` (open, inspect, search, close; a few hundred tokens), `edit` (adds create, edit with the
 * four common operations, validate and save) and `full` (every operation, and export). A path from the model goes through the folder sandbox.
 */
import { randomUUID } from 'node:crypto';
import * as path from 'node:path';
import { z } from 'zod';
import { Document, AstraError, BatchError } from '../api/document';
import { OperationSchema, parseBatch } from '../operation-schema';
import { describeOperation } from '../operation-reference';
import { operationActions } from '../operation-fields';
import { searchMatches } from '../search';
import { convertAstToHtml } from '../export/html';
import { convertAstToMarkdown } from '../export/markdown';
import { TEMPLATE_NAMES } from '../ooxml/new-document-parts';
import { getEngineErrorCode, getEngineRemedy } from '../errors';
import { redactHostPaths } from '../sandbox/paths';
import { PathSandbox } from './sandbox';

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
  /** Open documents that hold macros, keeping them as they are. The default is to refuse them. */
  allowMacros?: boolean;
}

export interface ToolDefinition {
  name: string;
  description: string;
  /** JSON Schema (draft 7) of the arguments. */
  inputSchema: Record<string, unknown>;
}

export type ToolOutcome = { ok: true; result: unknown } | { ok: false; error: { code: string; message: string; remedy?: string; details?: unknown } };

const SESSION = z.string().min(1).max(128).describe('The sessionId that open_document or new_document returned.');
const EDIT_ACTIONS = ['insert', 'replace', 'delete', 'style'] as const;

const READ_TOOLS = ['open_document', 'inspect_document', 'search_content', 'close_document'] as const;
const EDIT_TOOLS = [...READ_TOOLS, 'new_document', 'execute_batch', 'describe_operation', 'validate_document', 'save_document'] as const;
const FULL_TOOLS = [...EDIT_TOOLS, 'export_document'] as const;
const PROFILES: Record<ToolProfile, readonly string[]> = { read: READ_TOOLS, edit: EDIT_TOOLS, full: FULL_TOOLS };

/** The tools that read or write a file of the host: offered only with roots. */
const PATH_TOOLS: readonly string[] = ['open_document', 'save_document'];

const actionOf = (option: unknown): string => String(((option as { shape: { action: { value: unknown } } }).shape.action as { value: unknown }).value);

/** The operation schema for a profile: all operations for `full`, the four common ones for `edit`. */
function operationSchemaFor(profile: ToolProfile): z.ZodType {
  if (profile === 'full') return OperationSchema;
  const options = (OperationSchema as unknown as { options: unknown[] }).options.filter((o) => (EDIT_ACTIONS as readonly string[]).includes(actionOf(o)));
  return z.discriminatedUnion('action', options as never);
}

function schemaOf(shape: z.ZodRawShape): Record<string, unknown> {
  const raw = z.toJSONSchema(z.object(shape).strict(), { target: 'draft-7', io: 'input', reused: 'ref' }) as Record<string, unknown>;
  delete raw.$schema;
  return raw;
}

interface ToolSpec {
  name: string;
  description: string;
  shape: z.ZodRawShape;
}

function toolSpecs(profile: ToolProfile, withPaths: boolean): ToolSpec[] {
  const operations = operationSchemaFor(profile);
  const all: Record<string, Omit<ToolSpec, 'name'>> = {
    open_document: {
      description: 'Open a .docx file from the allowed folders. Returns the sessionId that the other tools need, and a short outline.',
      shape: { path: z.string().min(1).max(1024).describe('Path of a .docx file, relative to the first allowed folder or absolute inside one.') },
    },
    new_document: {
      description: 'Create a new document, optionally from Markdown. Returns a sessionId. Nothing is written to disk until save_document.',
      shape: {
        template: z.enum(TEMPLATE_NAMES as unknown as [string, ...string[]]).optional().describe('Starting template. The default is blank.'),
        markdown: z.string().max(2_000_000).optional().describe('Markdown to convert to the body of the document.'),
      },
    },
    inspect_document: {
      description: 'Read the document as rows of text, each with the id that edits use. fidelity outline shows headings only; standard shows every block.',
      shape: {
        sessionId: SESSION,
        fidelity: z.enum(['outline', 'compact', 'standard', 'full']).optional(),
        sectionId: z.string().min(1).max(256).optional().describe('Read only this section (an id from the outline).'),
        maxTextLength: z.number().int().min(1).max(10000).optional().describe('Cut each text after this many characters.'),
      },
    },
    search_content: {
      description: 'Find text in the whole document (body, tables, headers, footers, notes, comments). Returns hits with the node id to edit, 50 per page.',
      shape: {
        sessionId: SESSION,
        query: z.string().min(1).max(1000),
        regex: z.boolean().optional().describe('Read the query as a regular expression (up to 200 characters).'),
        caseSensitive: z.boolean().optional(),
        scope: z.enum(['body', 'comments', 'all']).optional(),
        section: z.string().max(256).optional().describe('Only hits below a heading that contains this text.'),
        includeDeleted: z.boolean().optional().describe('Also read text that a tracked change deleted.'),
        offset: z.number().int().min(0).optional(),
        limit: z.number().int().min(1).max(500).optional(),
      },
    },
    execute_batch: {
      description:
        'Apply operations in one atomic batch: when one fails, none is applied. Targets are ids from inspect_document or search_content. dryRun checks the batch and changes nothing.',
      shape: {
        sessionId: SESSION,
        operations: z.array(operations).min(1).max(200),
        dryRun: z.boolean().optional(),
        trackChanges: z.boolean().optional().describe('Record the edits as tracked changes. Operations may also set trackChanges themselves.'),
        author: z.string().trim().min(1).max(128).optional().describe('The author of the tracked changes.'),
      },
    },
    describe_operation: {
      description: 'Every field of one operation of execute_batch, with its allowed values and examples. Reads no document.',
      shape: { action: z.enum(operationActions() as [string, ...string[]]) },
    },
    validate_document: {
      description: 'Check the document against the Office schema, as save_document does. Errors that the file had when it was opened are reported separately.',
      shape: { sessionId: SESSION },
    },
    save_document: {
      description: 'Check the document against the Office schema and write it. Without path it writes to the file it was opened from. A document that fails the check is not written.',
      shape: { sessionId: SESSION, path: z.string().min(1).max(1024).optional().describe('Where to write; needed for a new document.') },
    },
    close_document: { description: 'Close the document and free the session. Unsaved edits are dropped.', shape: { sessionId: SESSION } },
    export_document: {
      description: 'Return the document as Markdown or HTML text.',
      shape: { sessionId: SESSION, format: z.enum(['markdown', 'html']) },
    },
  };
  // Without roots no tool names a file: the host keeps the documents (`adopt`, `document`) and saves them itself.
  return PROFILES[profile].filter((name) => withPaths || !PATH_TOOLS.includes(name)).map((name) => ({ name, ...all[name] }));
}

function describeTools(profile: ToolProfile, withPaths: boolean): ToolDefinition[] {
  return toolSpecs(profile, withPaths).map((t) => ({ name: t.name, description: t.description, inputSchema: schemaOf(t.shape) }));
}

const fail = (code: string, message: string, remedy?: string, details?: unknown): ToolOutcome => ({
  ok: false,
  error: { code, message, ...(remedy ? { remedy } : {}), ...(details !== undefined ? { details } : {}) },
});

function outcomeOfError(err: unknown): ToolOutcome {
  if (err instanceof BatchError) {
    return fail(err.code, err.message, err.remedy, { errors: err.result.errors, rollbackTriggered: err.result.rollbackTriggered });
  }
  if (err instanceof AstraError) return fail(err.code, err.message, err.remedy);
  const code = getEngineErrorCode(err) ?? 'E_STATE';
  const message = (err instanceof Error ? err.message : String(err)).replace(/^\[?E_[A-Z_]+\]?:?\s*/, '');
  const own = (err as { remedy?: unknown } | null)?.remedy;
  return fail(code, message, typeof own === 'string' && own ? own : getEngineRemedy(code));
}

export class AgentToolkit {
  private readonly sessions = new Map<string, Document>();
  private readonly sandbox: PathSandbox | null;
  private readonly profile: ToolProfile;
  private readonly options: AgentToolkitOptions;
  private readonly maxSessions: number;

  constructor(options: AgentToolkitOptions = {}) {
    this.options = options;
    this.profile = options.profile ?? 'edit';
    if (!(this.profile in PROFILES)) throw new AstraError('E_VALIDATION', `Unknown profile "${String(this.profile)}".`, 'Use read, edit or full.');
    this.sandbox = options.roots && options.roots.length > 0 ? new PathSandbox(options.roots) : null;
    this.maxSessions = options.maxSessions ?? 8;
  }

  /** The tools for the profile, with JSON Schema for the arguments. `open_document` is left out when there are no roots. */
  get definitions(): ToolDefinition[] {
    return describeTools(this.profile, this.sandbox !== null);
  }

  /** The tools as Anthropic Messages API `tools`. */
  asAnthropicTools(): { name: string; description: string; input_schema: Record<string, unknown> }[] {
    return this.definitions.map((d) => ({ name: d.name, description: d.description, input_schema: d.inputSchema }));
  }

  /** The tools as OpenAI Chat Completions `tools`. */
  asOpenAITools(): { type: 'function'; function: { name: string; description: string; parameters: Record<string, unknown> } }[] {
    return this.definitions.map((d) => ({ type: 'function', function: { name: d.name, description: d.description, parameters: d.inputSchema } }));
  }

  /** Puts a document that the host opened into the session list, so that the agent can use it. Returns its sessionId. */
  adopt(doc: Document): string {
    this.assertRoom();
    const id = `sess_${randomUUID()}`;
    this.sessions.set(id, doc);
    return id;
  }

  /** The document behind a sessionId, for the host to read or save. */
  document(sessionId: string): Document | undefined {
    return this.sessions.get(sessionId);
  }

  /** Closes every open document. */
  async closeAll(): Promise<void> {
    const open = [...this.sessions.values()];
    this.sessions.clear();
    await Promise.allSettled(open.map((d) => d.close()));
  }

  private assertRoom(): void {
    if (this.sessions.size >= this.maxSessions) {
      throw new AstraError('E_QUOTA', `${this.sessions.size} documents are open (the limit is ${this.maxSessions}).`, 'Close a document with close_document first.');
    }
  }

  private session(args: Record<string, unknown>): Document {
    const id = args.sessionId;
    const doc = typeof id === 'string' ? this.sessions.get(id) : undefined;
    if (!doc) throw new AstraError('E_STATE', `There is no open document with sessionId ${JSON.stringify(id)}.`, 'Call open_document or new_document, and use the sessionId it returns.');
    return doc;
  }

  /** Runs one tool call. It does not throw: a failure is `{ ok: false, error }` with a code and a remedy that the model can act on. */
  async call(name: string, rawArgs: unknown): Promise<ToolOutcome> {
    const offered = this.definitions.some((d) => d.name === name);
    if (!offered) return fail('E_VALIDATION', `The tool "${name}" is not available in the ${this.profile} profile.`, `Use one of: ${this.definitions.map((d) => d.name).join(', ')}.`);
    const args = (rawArgs ?? {}) as Record<string, unknown>;
    if (typeof args !== 'object' || Array.isArray(args)) return fail('E_VALIDATION', 'The arguments must be an object.', 'Send a JSON object.');
    const spec = toolSpecs(this.profile, this.sandbox !== null).find((t) => t.name === name)!;
    const checked = z.object(spec.shape).strict().safeParse(args);
    if (!checked.success) {
      const issue = checked.error.issues[0];
      return fail('E_VALIDATION', `${issue.path.join('.') || 'arguments'}: ${issue.message}`, 'Fix the arguments to match the tool schema and retry.');
    }
    let outcome: ToolOutcome;
    try {
      outcome = { ok: true, result: await this.run(name, args) };
    } catch (err) {
      outcome = outcomeOfError(err);
    }
    return this.publish(outcome);
  }

  /**
   * What the model sees: no folder of the host. Paths inside the allowed folders are shown relative to them (and work
   * when passed back); every other absolute path is redacted. The host reads real paths from `document(sessionId)`.
   */
  private publish(outcome: ToolOutcome): ToolOutcome {
    // A result can hold document text, which may name a path of its own ("/usr/bin"): only the allowed folders are
    // taken out of it. An error names no document text worth keeping, so every absolute path in it is redacted. Each
    // string is changed on its own, so no JSON escape can break.
    const sandbox = this.sandbox;
    const hide = (text: string): string => {
      const shown = sandbox ? sandbox.hide(text) : text;
      return outcome.ok ? shown : redactHostPaths(shown);
    };
    const walk = (value: unknown): unknown => {
      if (typeof value === 'string') return hide(value);
      if (Array.isArray(value)) return value.map(walk);
      const plain = value !== null && typeof value === 'object' && [Object.prototype, null].includes(Object.getPrototypeOf(value));
      if (plain) return Object.fromEntries(Object.entries(value as object).map(([k, v]) => [k, walk(v)]));
      return value;
    };
    return walk(outcome) as ToolOutcome;
  }


  /**
   * The folder that image files of a batch are read from. The engine takes one folder per batch, so the root is the one that holds the images the
   * operations name (a relative path is read from the first root); images from two roots in one batch are refused with a remedy.
   */
  private allowedDirFor(operations: readonly unknown[]): string | undefined {
    if (!this.sandbox) return undefined;
    const roots = new Set<string>();
    for (const op of operations) {
      const file = (op as { filePath?: unknown } | null)?.filePath;
      if (typeof file === 'string') roots.add(this.sandbox.rootOf(file));
    }
    if (roots.size > 1) {
      throw new AstraError('E_VALIDATION', `The images of one batch come from ${roots.size} different allowed folders.`, 'Send one batch for each folder, or copy the images into one folder.');
    }
    return [...roots][0] ?? this.sandbox.roots[0];
  }

  private async run(name: string, args: Record<string, unknown>): Promise<unknown> {
    switch (name) {
      case 'open_document': {
        this.assertRoom();
        const file = this.sandbox!.resolve(args.path);
        const doc = await Document.open(file, { ...(this.options.allowMacros ? { allowMacros: true } : {}), ...(this.options.author ? { author: this.options.author } : {}) });
        const sessionId = this.adopt(doc);
        return { sessionId, path: file, outline: await doc.inspect({ fidelity: 'outline' }) };
      }
      case 'new_document': {
        this.assertRoom();
        const doc = await Document.create({ ...(args.template ? { template: args.template as never } : {}), ...(typeof args.markdown === 'string' ? { markdown: args.markdown } : {}) });
        return { sessionId: this.adopt(doc), outline: await doc.inspect({ fidelity: 'outline' }) };
      }
      case 'inspect_document':
        return { text: await this.session(args).inspect(args as never) };
      case 'search_content': {
        const { sessionId: _s, query, ...options } = args;
        void _s;
        const found = await this.session(args).search(String(query), options as never);
        // The same shape as MCP `search_content`, from the same function: `matches[].id` is the target for an edit.
        return { total: found.total, matches: searchMatches(found.hits), ...(found.nextOffset !== undefined ? { nextOffset: found.nextOffset } : {}) };
      }
      case 'execute_batch': {
        const doc = this.session(args);
        const allowed = this.profile === 'full' ? null : (EDIT_ACTIONS as readonly string[]);
        const ops = args.operations as { action?: unknown }[];
        const refused = allowed ? ops.find((o) => !allowed.includes(String(o?.action))) : undefined;
        if (refused) throw new AstraError('E_VALIDATION', `The operation "${String(refused.action)}" is not available in the ${this.profile} profile.`, `Use ${EDIT_ACTIONS.join(', ')}, or create the toolkit with profile "full".`);
        const parsed = parseBatch({ operations: ops });
        if (!parsed.ok) throw new AstraError('E_VALIDATION', parsed.errors.map((e) => `${e.path}: ${e.message}`).join('; '), 'Fix the operations and retry; nothing was applied.');
        const author = typeof args.author === 'string' ? args.author : this.options.author;
        const roots = this.allowedDirFor(ops);
        const track = args.trackChanges === true;
        const withAuthor = parsed.batch.operations.map((op) => {
          const o = op as { author?: string; trackChanges?: boolean };
          return { ...op, ...(author && o.author === undefined ? { author } : {}), ...(track && o.trackChanges === undefined ? { trackChanges: true } : {}) };
        }) as never;
        const result = await doc.batch(withAuthor, {
          ...(args.dryRun === true ? { dryRun: true } : {}),
          ...(roots ? { allowedDir: roots } : {}),
        });
        const { dryRunBytes: _bytes, ...rest } = result;
        void _bytes;
        return rest;
      }
      case 'describe_operation':
        return describeOperation(String(args.action));
      case 'validate_document': {
        const doc = this.session(args);
        await doc.toBuffer();
        return { valid: true };
      }
      case 'save_document': {
        const doc = this.session(args);
        if (!this.sandbox) throw new AstraError('E_STATE', 'This toolkit has no folders to write to.', 'Give createAgentToolkit roots, or save the document from your own code: toolkit.document(sessionId).save(path).');
        const target = typeof args.path === 'string' ? this.sandbox.resolve(args.path) : undefined;
        if (target === undefined && doc.path === null) throw new AstraError('E_VALIDATION', 'This document has no file yet.', 'Pass a path.');
        if (target === undefined) this.sandbox.resolve(doc.path);
        const saved = await doc.save(target);
        return { ...saved, path: path.resolve(saved.path ?? target ?? doc.path ?? '') };
      }
      case 'close_document': {
        const doc = this.session(args);
        this.sessions.delete(String(args.sessionId));
        await doc.close();
        return { closed: true };
      }
      case 'export_document': {
        const doc = this.session(args);
        return { format: args.format, text: args.format === 'html' ? convertAstToHtml(doc.ast) : convertAstToMarkdown(doc.ast) };
      }
      default:
        throw new AstraError('E_VALIDATION', `Unknown tool "${name}".`);
    }
  }
}

/** Creates an `AgentToolkit`. */
export function createAgentToolkit(options: AgentToolkitOptions = {}): AgentToolkit {
  return new AgentToolkit(options);
}
