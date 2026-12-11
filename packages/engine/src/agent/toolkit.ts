/**
 * Tools for an AI agent that edits Word files, with no transport: the host passes the tool list to a model (OpenAI, Anthropic, Vercel AI SDK,
 * LangGraph, or a loop of its own) and sends each tool call to `call`. The tools work on `Document`s that the toolkit keeps by session id.
 *
 * Three profiles give three sizes of tool list: `read` (open, inspect, search, close; a few hundred tokens), `edit` (adds create, edit with the
 * four common operations, validate and save) and `full` (every operation, and export). A path from the model goes through the folder sandbox.
 */
import { randomUUID } from 'node:crypto';
import * as fs from 'node:fs';
import * as path from 'node:path';
import { z } from 'zod';
import { Document, AstraError, BatchError } from '../api/document';
import { parseBatch } from '../operation-schema';
import { describeOperation } from '../operation-reference';
import { operationActions, operationCheatSheet } from '../operation-fields';
import { SanitizeOptionsSchema, validateSanitizeOptionsStrict, PII_COVERAGE, piiCoverageSentence } from '../sanitizer';
import { searchMatches } from '../search';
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

/**
 * The tool names of each profile, and the order they are listed in. `read` and `edit` are the same lists as the Python `AgentTools`
 * (`tests/parity/agent-tools.json`); `full` is every tool that this toolkit has.
 */
const READ_TOOLS = ['open_document', 'inspect_document', 'search_content', 'close_document'] as const;
const EDIT_TOOLS = [...READ_TOOLS, 'new_document', 'execute_batch', 'describe_operation', 'validate_document', 'save_document'] as const;
const FULL_TOOLS = [
  ...EDIT_TOOLS,
  'compose_document',
  'import_document',
  'get_stats',
  'normalize_document',
  'sanitize_document',
  'export_document',
] as const;
const PROFILES: Record<ToolProfile, readonly string[]> = { read: READ_TOOLS, edit: EDIT_TOOLS, full: FULL_TOOLS };

/** The tools that read or write a file of the host: offered only with roots. */
const PATH_TOOLS: readonly string[] = ['open_document', 'save_document', 'import_document'];
/** The parameters that name a file of the host: left out of a tool's schema when there are no roots. */
const PATH_PARAMS: Record<string, readonly string[]> = { new_document: ['outPath'], export_document: ['outPath'] };

/** The operation actions that a profile allows. */
const actionsOf = (profile: ToolProfile): string[] => (profile === 'full' ? operationActions() : [...EDIT_ACTIONS]);

function schemaOf(shape: z.ZodRawShape): Record<string, unknown> {
  const raw = z.toJSONSchema(z.object(shape).strict(), { target: 'draft-7', io: 'input', reused: 'ref' }) as Record<string, unknown>;
  delete raw.$schema;
  return raw;
}

/**
 * The `operations` of `execute_batch` in the short form that the MCP server publishes: an object with an `action`, and a line that names every
 * action with its operations. The fields of an action come from `describe_operation`. The call is checked against the full schema.
 */
function operationsSchemaFor(profile: ToolProfile): z.ZodType {
  const actions = actionsOf(profile);
  const item = z
    .looseObject({
      action: z.enum(actions as [string, ...string[]]),
      operation: z.string().optional(),
      target: z.string().optional(),
      anchor: z.string().optional(),
      position: z.enum(['before', 'after']).optional(),
      text: z.string().optional(),
    })
    .describe(`One operation. Fields depend on the action: call describe_operation({action}) for the exact fields, which are required, and examples. Actions: ${operationCheatSheet(actions)}.`);
  return z.array(item).min(1).max(profile === 'full' ? 500 : 200);
}

interface ToolSpec {
  name: string;
  description: string;
  shape: z.ZodRawShape;
}

const PAGE = z.object({ size: z.unknown().optional(), orientation: z.enum(['portrait', 'landscape']).optional(), margins: z.unknown().optional() }).strict();
const COMPOSE_MARKDOWN_MAX = 500_000;

function toolSpecs(profile: ToolProfile, withPaths: boolean): ToolSpec[] {
  const actions = actionsOf(profile);
  const all: Record<string, Omit<ToolSpec, 'name'>> = {
    open_document: {
      description: 'Open a .docx file from the allowed folders. Returns the sessionId that the other tools need, and a short outline.',
      shape: {
        path: z.string().min(1).max(1024).describe('Path of a .docx file, relative to the first allowed folder or absolute inside one.'),
        stripMacros: z.boolean().optional().describe('Open a macro-enabled file with its macros removed. Without it a file that holds macros is refused.'),
        author: z.string().trim().min(1).max(128).optional().describe('The author of tracked changes and comments that an operation does not name.'),
      },
    },
    new_document: {
      description:
        'Create a new document from a template (blank, report, memo and others), in memory, or written to outPath when it is given. Returns a sessionId. In memory, nothing is written until save_document with an outPath. Add content with compose_document.',
      shape: {
        outPath: z.string().min(1).max(1024).optional().describe('A .docx path inside the allowed folders. Leave it out to keep the document in memory.'),
        template: z.enum(TEMPLATE_NAMES as unknown as [string, ...string[]]).optional().describe('Starting template. The default is blank.'),
        page: PAGE.optional().describe('Paper, orientation and margins: {size, orientation, margins}.'),
        force: z.boolean().optional().describe('Overwrite an existing file at outPath.'),
        author: z.string().trim().min(1).max(128).optional().describe('The author of tracked changes and comments that an operation does not name.'),
      },
    },
    compose_document: {
      description:
        'Add content written in Markdown to the open document: headings, paragraphs, lists, tables, code, callouts. It appends, or goes against anchor (a node id, start or end) with position before or after. Nothing is applied when the Markdown has a mistake.',
      shape: {
        sessionId: SESSION,
        markdown: z.string().min(1).max(COMPOSE_MARKDOWN_MAX),
        template: z.enum(TEMPLATE_NAMES as unknown as [string, ...string[]]).optional().describe('Require the document to still be a fresh one of this template.'),
        dollarMath: z.boolean().optional().describe('Read $...$ as inline math (off by default: prices can look like math).'),
        anchor: z.string().min(1).max(256).optional().describe('A node id, start or end. Without it the content goes at the end.'),
        position: z.enum(['before', 'after']).optional().describe('Which side of anchor the first block goes on. The default is after. Needs anchor.'),
      },
    },
    import_document: {
      description: 'Add the content of a Markdown file (.md, .markdown or .txt) from the allowed folders to the open document, as compose_document does.',
      shape: {
        sessionId: SESSION,
        path: z.string().min(1).max(1024).describe('A Markdown file inside the allowed folders.'),
        template: z.enum(TEMPLATE_NAMES as unknown as [string, ...string[]]).optional(),
        dollarMath: z.boolean().optional(),
      },
    },
    inspect_document: {
      description:
        'Read the document as rows of text, each with the id that edits use. fidelity outline shows headings only; standard shows every block. A long document comes in windows: offset and limit, or aroundNode with window. include revisions or comments adds the tracked changes and comment threads.',
      shape: {
        sessionId: SESSION,
        fidelity: z.enum(['outline', 'compact', 'standard', 'full']).optional(),
        sectionId: z.string().min(1).max(256).optional().describe('Read only this section (an id from the outline).'),
        maxTextLength: z.number().int().min(1).max(10000).optional().describe('Cut each text after this many characters.'),
        offset: z.number().int().min(0).optional().describe('The first node of the window (default 0).'),
        limit: z.number().int().min(1).max(500).optional().describe('How many nodes the window holds (default 50).'),
        aroundNode: z.string().min(1).max(256).optional().describe('Read the nodes around this id instead of a window from offset.'),
        window: z.number().int().min(0).max(200).optional().describe('With aroundNode: how many nodes on each side (default 5).'),
        maxTokens: z.number().int().min(100).max(200000).optional().describe('Cut the window on a whole row when its text passes this many tokens.'),
        include: z.array(z.enum(['comments', 'revisions'])).max(2).optional().describe('Also list the comment threads and the tracked changes.'),
        reviewOffset: z.number().int().min(0).optional(),
        reviewLimit: z.number().int().min(1).max(500).optional(),
        commentId: z.number().int().min(0).optional().describe('One comment thread in full. Needs include comments.'),
        revisionId: z.number().int().min(0).optional().describe('One tracked change in full. Needs include revisions.'),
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
        'Apply operations in one atomic batch: when one fails, none is applied. Targets are ids from inspect_document or search_content. dryRun checks the batch and changes nothing. Call describe_operation for the fields of an action.',
      shape: {
        sessionId: SESSION,
        operations: operationsSchemaFor(profile),
        dryRun: z.boolean().optional().describe('Check the batch and report what it would do, without changing the document.'),
        sequential: z.boolean().optional().describe('Run the operations in the order listed (default). false runs them in a fixed order that avoids conflicts.'),
        rollbackOnError: z.boolean().optional().describe('Undo the whole batch when one operation fails (default true).'),
        maxSteps: z.number().int().min(1).optional().describe('The most steps that this batch may take.'),
      },
    },
    describe_operation: {
      description: `Every field of one operation of execute_batch, with its allowed values and examples. Reads no document.${profile === 'full' ? '' : ` The ${profile} profile allows ${actions.join(', ')}.`}`,
      shape: { action: z.enum(actions as [string, ...string[]]) },
    },
    validate_document: {
      description:
        'Check the document against the Office schema, as save_document does. Says whether it is valid, whether save_document would write it (errors that the file already had when it was opened do not stop a save), and which errors the edits added.',
      shape: { sessionId: SESSION },
    },
    get_stats: {
      description: 'Count the words, paragraphs, tables, callouts and images, and estimate the pages. Reads only.',
      shape: { sessionId: SESSION },
    },
    normalize_document: {
      description: 'Repair what the engine can repair in the document (the supported repairs of astra normalize). When the result is still invalid, the document is put back as it was.',
      shape: { sessionId: SESSION },
    },
    sanitize_document: {
      description:
        'Remove what the document carries without showing: edit-session ids, author names, picture metadata, personal data, and on request tracked changes and comments. It changes the open document. Check the report before you send the file out.',
      shape: { sessionId: SESSION, ...SanitizeOptionsSchema.shape },
    },
    save_document: {
      description: 'Check the document against the Office schema and write it. Without outPath it writes to the file it was opened from. A document that fails the check is not written.',
      shape: {
        sessionId: SESSION,
        outPath: z.string().min(1).max(1024).optional().describe('Where to write; needed for a document that has no file yet.'),
        copy: z.boolean().optional().describe('Write a copy and leave the document as it is: its own file and its unsaved changes.'),
      },
    },
    close_document: { description: 'Close the document and free the session. Unsaved edits are dropped.', shape: { sessionId: SESSION } },
    export_document: {
      description:
        'Return the document as Markdown or HTML text in content, or write it to outPath. pdf needs outPath and a renderer on the host (Word on Windows, or LibreOffice). view original shows the text without the tracked changes.',
      shape: {
        sessionId: SESSION,
        format: z.enum(['html', 'markdown', 'md', 'pdf']),
        outPath: z.string().min(1).max(1024).optional().describe('Where to write the export (inside the allowed folders).'),
        view: z.enum(['final', 'original']).optional().describe('HTML and Markdown: final (default) accepts the tracked changes, original rejects them.'),
      },
    },
  };
  const dropped = (name: string): readonly string[] => (withPaths ? [] : (PATH_PARAMS[name] ?? []));
  // Without roots no tool names a file: the host keeps the documents (`adopt`, `document`) and saves them itself.
  return PROFILES[profile]
    .filter((name) => withPaths || !PATH_TOOLS.includes(name))
    .map((name) => {
      const spec = all[name];
      const shape = Object.fromEntries(Object.entries(spec.shape).filter(([key]) => !dropped(name).includes(key)));
      return { name, ...spec, shape };
    });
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
    if (!doc) throw new AstraError('E_SESSION', `There is no open document with sessionId ${JSON.stringify(id)}.`, 'Call open_document or new_document, and use the sessionId it returns.');
    return doc;
  }

  /** Runs one tool call. It does not throw: a failure is `{ ok: false, error }` with a code and a remedy that the model can act on. */
  async call(name: string, rawArgs: unknown): Promise<ToolOutcome> {
    const offered = this.definitions.some((d) => d.name === name);
    if (!offered) return fail('E_VALIDATION', `The tool "${name}" is not available in the ${this.profile} profile.`, `Use one of: ${this.definitions.map((d) => d.name).join(', ')}.`);
    const args = (rawArgs ?? {}) as Record<string, unknown>;
    if (typeof args !== 'object' || Array.isArray(args)) return fail('E_VALIDATION', 'The arguments must be an object.', 'Send a JSON object.');
    // An action that this profile does not offer gets a plain answer that names the way to it, not the schema's list of options.
    if (this.profile !== 'full') {
      const asked = name === 'describe_operation' ? [args.action] : name === 'execute_batch' && Array.isArray(args.operations) ? (args.operations as { action?: unknown }[]).map((o) => o?.action) : [];
      const refused = asked.find((a) => typeof a === 'string' && !(EDIT_ACTIONS as readonly string[]).includes(a));
      if (refused !== undefined) {
        return fail('E_VALIDATION', `The operation "${String(refused)}" is not available in the ${this.profile} profile.`, `Use ${EDIT_ACTIONS.join(', ')}, or create the toolkit with profile "full".`);
      }
    }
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
        const author = typeof args.author === 'string' ? args.author : this.options.author;
        const doc = await Document.open(file, {
          ...(this.options.allowMacros ? { allowMacros: true } : {}),
          ...(args.stripMacros === true ? { stripMacros: true } : {}),
          ...(author ? { author } : {}),
        });
        const sessionId = this.adopt(doc);
        return { sessionId, path: file, outline: await doc.inspect({ fidelity: 'outline' }) };
      }
      case 'new_document': {
        this.assertRoom();
        const target = typeof args.outPath === 'string' ? this.sandbox!.resolveForWrite(args.outPath, ['.docx'], 'Use a .docx path relative to the allowed folders, such as report.docx.') : undefined;
        if (target !== undefined && args.force !== true && fs.existsSync(target)) {
          throw new AstraError('E_CONFLICT', 'The file already exists.', 'Pass force: true to overwrite it, or choose another outPath.');
        }
        const author = typeof args.author === 'string' ? args.author : this.options.author;
        const doc = await Document.create({
          ...(args.template ? { template: args.template as never } : {}),
          ...(args.page ? { page: args.page as never } : {}),
          ...(author ? { author } : {}),
        });
        if (target !== undefined) {
          try {
            await doc.save(target);
          } catch (err) {
            await doc.close();
            throw err;
          }
        }
        return { sessionId: this.adopt(doc), ...(target !== undefined ? { path: target } : {}), outline: await doc.inspect({ fidelity: 'outline' }) };
      }
      case 'compose_document': {
        const doc = this.session(args);
        const result = await doc.compose(String(args.markdown), {
          ...(args.template ? { template: args.template as never } : {}),
          ...(args.dollarMath === true ? { dollarMath: true } : {}),
          ...(typeof args.anchor === 'string' ? { anchor: args.anchor } : {}),
          ...(args.position ? { position: args.position as never } : {}),
          ...(this.sandbox ? { allowedDir: this.sandbox.roots[0] } : {}),
        });
        return { sessionId: args.sessionId, appliedCount: result.appliedCount, ...(result.warnings?.length ? { warnings: result.warnings } : {}), dirty: doc.isDirty };
      }
      case 'import_document': {
        const doc = this.session(args);
        const file = this.sandbox!.resolveFile(args.path, ['.md', '.markdown', '.txt'], 'Use a Markdown file path relative to the allowed folders, such as notes.md.');
        let markdown: string;
        try {
          markdown = fs.readFileSync(file, 'utf8');
        } catch (err) {
          throw new AstraError('E_NOT_FOUND', `Cannot read the file: ${(err as NodeJS.ErrnoException).code ?? 'error'}.`, 'Check the path.');
        }
        const result = await doc.compose(markdown, {
          ...(args.template ? { template: args.template as never } : {}),
          ...(args.dollarMath === true ? { dollarMath: true } : {}),
          allowedDir: path.dirname(file),
        });
        return { sessionId: args.sessionId, appliedCount: result.appliedCount, ...(result.warnings?.length ? { warnings: result.warnings } : {}), dirty: doc.isDirty };
      }
      case 'inspect_document': {
        const { sessionId, ...options } = args;
        const doc = this.session(args);
        const read = await doc.read(options as never);
        return { sessionId, dirty: doc.isDirty, ...read };
      }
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
        if (!parsed.ok) throw new AstraError('E_VALIDATION', parsed.errors.map((e) => `${e.path}: ${e.message}`).join('; '), 'Fix the operations and retry; nothing was applied. describe_operation gives the fields of an action.');
        const author = this.options.author;
        const roots = this.allowedDirFor(ops);
        const withAuthor = parsed.batch.operations.map((op) => {
          const o = op as { author?: string };
          return { ...op, ...(author && o.author === undefined ? { author } : {}) };
        }) as never;
        const result = await doc.batch(withAuthor, {
          ...(args.dryRun === true ? { dryRun: true } : {}),
          ...(typeof args.sequential === 'boolean' ? { sequential: args.sequential } : {}),
          ...(typeof args.rollbackOnError === 'boolean' ? { rollbackOnError: args.rollbackOnError } : {}),
          ...(typeof args.maxSteps === 'number' ? { maxSteps: args.maxSteps } : {}),
          ...(roots ? { allowedDir: roots } : {}),
        });
        const { dryRunBytes: _bytes, ...rest } = result;
        void _bytes;
        return { sessionId: args.sessionId, dirty: doc.isDirty, ...rest };
      }
      case 'describe_operation':
        return describeOperation(String(args.action));
      case 'validate_document': {
        const doc = this.session(args);
        const v = await doc.validate();
        return {
          sessionId: args.sessionId,
          dirty: doc.isDirty,
          validation: { valid: v.valid, errorCount: v.errors.length, errors: v.errors.slice(0, 20) },
          savable: v.savable,
          preExistingErrors: v.preExistingErrors,
          introducedErrors: v.introducedErrors.slice(0, 20),
          ...(v.valid ? {} : { normalizeHint: 'Call normalize_document to attempt the supported repairs, then validate_document again.' }),
        };
      }
      case 'get_stats': {
        const doc = this.session(args);
        return { sessionId: args.sessionId, dirty: doc.isDirty, ...(await doc.stats()) };
      }
      case 'normalize_document': {
        const doc = this.session(args);
        return { sessionId: args.sessionId, ...(await doc.normalize()), dirty: doc.isDirty };
      }
      case 'sanitize_document': {
        const doc = this.session(args);
        const { sessionId: _s, ...rest } = args;
        void _s;
        // A model may not keep macros: allowMacros is accepted for the schema, and only the host's own option lets them stay.
        const { options } = validateSanitizeOptionsStrict({ ...rest, ...(this.options.allowMacros ? {} : { allowMacros: false }) });
        const report = await doc.scrub(options);
        return { sessionId: args.sessionId, dirty: doc.isDirty, ...report, piiCoverage: PII_COVERAGE, piiNote: piiCoverageSentence() };
      }
      case 'save_document': {
        const doc = this.session(args);
        if (!this.sandbox) throw new AstraError('E_STATE', 'This toolkit has no folders to write to.', 'Give createAgentToolkit roots, or save the document from your own code: toolkit.document(sessionId).save(path).');
        const target = typeof args.outPath === 'string' ? this.sandbox.resolveForWrite(args.outPath, ['.docx'], 'Use a .docx path relative to the allowed folders, such as report.docx.') : undefined;
        if (target === undefined && doc.path === null) throw new AstraError('E_VALIDATION', 'This document has no file yet.', 'Pass outPath.');
        if (target === undefined) this.sandbox.resolve(doc.path);
        if (args.copy === true) {
          if (target === undefined) throw new AstraError('E_VALIDATION', 'copy writes a copy, so it needs an outPath.', 'Pass outPath with copy: true, or leave copy out.');
          const bytes = await doc.toBuffer();
          fs.writeFileSync(target, bytes);
          return { sessionId: args.sessionId, path: target, bytes: bytes.length, copy: true, dirty: doc.isDirty };
        }
        const saved = await doc.save(target);
        return { sessionId: args.sessionId, ...saved, path: path.resolve(saved.path ?? target ?? doc.path ?? ''), dirty: doc.isDirty };
      }
      case 'close_document': {
        const doc = this.session(args);
        this.sessions.delete(String(args.sessionId));
        await doc.close();
        return { closed: true };
      }
      case 'export_document': {
        const doc = this.session(args);
        const format = args.format === 'md' ? 'markdown' : String(args.format);
        const target =
          typeof args.outPath === 'string'
            ? this.sandbox!.resolveForWrite(args.outPath, format === 'pdf' ? ['.pdf'] : format === 'html' ? ['.html', '.htm'] : ['.md', '.markdown'], `Use a ${format === 'pdf' ? '.pdf' : format === 'html' ? '.html' : '.md'} path relative to the allowed folders.`)
            : undefined;
        if (format === 'pdf') {
          if (target === undefined) throw new AstraError('E_VALIDATION', 'A PDF is written to a file, so export_document needs an outPath.', 'Pass outPath ending in .pdf.');
          const { pdf, conversion } = await doc.toPdf();
          fs.writeFileSync(target, pdf);
          return { sessionId: args.sessionId, format, path: target, bytes: pdf.length, ...(conversion ? { conversion } : {}) };
        }
        const original = args.view === 'original';
        const text = format === 'html' ? await doc.toHtml({ view: original ? 'original' : 'final' }) : await doc.toMarkdown({ view: original ? 'original' : 'final' });
        if (target !== undefined) {
          fs.writeFileSync(target, text, 'utf8');
          return { sessionId: args.sessionId, format, path: target, bytes: Buffer.byteLength(text), dirty: doc.isDirty };
        }
        return { sessionId: args.sessionId, format, content: text, bytes: Buffer.byteLength(text), dirty: doc.isDirty };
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
