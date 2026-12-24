// Supported entry point: `Document` from `@attentionform/astra-engine`.
// One object for a Word document: open or create it, edit it with methods or batches, read and search it, and write it out checked against the Office schema.
// Every edit still goes through `OperationEngine`; this class adds the bookkeeping that a caller would otherwise write by hand.

import { secureMkdtemp } from '../tmp';
import * as fsp from 'node:fs/promises';
import * as fs from 'node:fs';
import { createHash } from 'node:crypto';
import * as path from 'node:path';
import { DocxParser, readDocxFileBuffer } from '../parser';
import { assertFileUnchanged, isSameFile } from '../file-fingerprint';
import { composeDocument } from '../compose/markdown';
import type { ComposeOptions } from '../compose/markdown';
import { OperationEngine } from '../operation-engine';
import { describeOperation } from '../operation-reference';
import type { BatchPayload, ExecutionResult, OperationEngineOptions } from '../operation-engine';
import { validateOperationsStrict } from '../operation-schema';
import { operationIssueRemedy, type OperationIssue } from '../operation-hints';
import type { OperationInput } from '../operation-schema';
import { validateDocxBuffer, OoxmlValidationError } from '../ooxml/validator-gate';
import type { ValidationError, ValidationResult } from '../ooxml/validator-gate';
import { buildBaseline, judgeAgainstBaseline, BASELINE_MAX_ERRORS } from '../ooxml/validation-baseline';
import type { ValidationBaseline } from '../ooxml/validation-baseline';
import { resolveOfficeVersion } from '../ooxml/office-version';
import type { OfficeVersion } from '../ooxml/office-version';
import type { TemplateName } from '../ooxml/new-document-parts';
import { isTemplateFileRef } from '../templates/custom-template';
import { guideOfTemplate, isMarkdownTemplateRef, loadMarkdownTemplate } from '../compose/markdown-template-file';
import type { NewPageOptions } from '../templates/page';
import { ToonGenerator, withSectionList } from '../toon';
import { readDocument } from '../read-document';
import type { ReadDocumentOptions } from '../read-document';
import { convertAstToHtml } from '../export/html';
import { exportView } from '../export/view';
import type { ExportView } from '../export/view';
import { convertAstToMarkdown } from '../export/markdown';
import type { ToonRequest } from '../toon';
import { searchDocument } from '../search';
import type { SearchOptions, SearchResult } from '../search';
import { lintDocumentStyle, chartXmlGetterForAst } from '../style-guide/lint';
import type { StyleWarning } from '../style-guide/lint';
import { sanitizeDocxBuffer } from '../sanitizer';
import AdmZip from '../adm-zip-safe';
import { computeDocStats, roundedPageTerms } from '../stats';
import type { DocStats } from '../stats';
import { repairDocxBuffer } from '../ooxml/repair';
import type { SanitizeChoices, SanitizeOutcome } from '../sanitizer';
import { convertDocxToPdfDetailed } from '../export/pdf';
import type { PdfConversionResult, PdfExportOptions } from '../export/pdf';
import { atomicWriteFile } from '../document-manager';
import { refreshAstInPlace } from '../ast-refresh';
import { cloneAST } from '../ast';
import { assertGitHistoryReady, commitChange, commitStateIfDiffersFromHead, getHistory, getRepoDir, initAstraRepo, isTrackedPackageFile, chosenAuthor } from '../git';
import { getEngineErrorCode, getEngineRemedy, isEngineErrorCode, outsideQuotations, splitAtRemedy } from '../errors';
import type { EngineErrorCode } from '../errors';
import type { DocumentAST } from '../ast';

/**
 * The error that `Document` throws. Handle a failure by its `code` (one of `ENGINE_ERROR_CODES`); `remedy` says what to do about it.
 * A failed batch is a `BatchError`, a file that fails the Office schema is an `OoxmlValidationError`, and a document that is closed or has no file path is an `AstraError` with code `E_STATE`.
 */
/** The engine is shared with the MCP server and the command line, and its advice names their tools and flags: a library caller has methods. */
const LIBRARY_WORDS: ReadonlyArray<readonly [RegExp, string]> = [
  [/; MCP execute_batch allowedDir; CLI batch --allowed-dir/g, ''],
  [/\s*\(CLI --allowed-dir\)/g, ''],
  [/--allowed-dir\b/g, 'allowedDir'],
  [/`astra search [^`]*`|\bastra search <docx> <text>|\bastra search\b/g, 'doc.search()'],
  [/`astra inspect`|\bastra inspect\b|\bget_document_toon(\(\))?|\binspect_document\b/g, 'doc.inspect()'],
  [/\bsearch_content\b/g, 'doc.search()'],
  [/\bopen_document\b/g, 'Document.open()'],
  [/\bnew_document\b/g, 'Document.create()'],
  [/\bsave_document\b/g, 'doc.save()'],
  [/\bclose_document\b/g, 'doc.close()'],
  [/\bexecute_batch\b/g, 'doc.batch()'],
  [/\bcompose_document\b/g, 'doc.compose()'],
];
const inLibraryWords = (text: string): string => outsideQuotations(text, (words) => LIBRARY_WORDS.reduce((said, [from, to]) => said.replace(from, to), words));

export class AstraError extends Error {
  public readonly code: EngineErrorCode;
  public readonly remedy: string;

  constructor(code: EngineErrorCode, message: string, remedy?: string, options?: { cause?: unknown }) {
    super(inLibraryWords(message), options);
    this.name = 'AstraError';
    this.code = code;
    this.remedy = inLibraryWords(remedy ?? getEngineRemedy(code));
  }
}

/** A batch that did not apply. Nothing was changed (the batch is atomic). `result` is what `OperationEngine.executeBatch` reported. */
export class BatchError extends AstraError {
  public readonly result: ExecutionResult;

  constructor(result: ExecutionResult) {
    const first = result.errors[0];
    const raw = first ? String(first.error) : 'The batch failed.';
    const line = raw.split('\n')[0].slice(0, 2000);
    // The operation's own remedy first, then one written into its error text ("... Remedy: ..."), then the hint. The engine's generic remedy
    // names command-line steps, so an SDK caller gets one in its own terms instead.
    const said = splitAtRemedy(line);
    const embedded = said.remedy;
    const remedy = first?.remedy ?? first?.libraryRemedy ?? embedded ?? first?.hint ?? 'Read current node ids with doc.search() or doc.inspect(), fix the operation and retry.';
    // The remedy is in `remedy` and only there.
    super(getEngineErrorCode(raw) ?? 'E_VALIDATION', `Batch failed at operation ${first ? first.operationIndex : 0}: ${said.words.trim()}`, remedy);
    this.name = 'BatchError';
    this.result = result;
  }
}

/** The tools whose work is a recorded version. */
const NEEDS_VERSIONS: ReadonlySet<string> = new Set(['preview_revert', 'revert_document', 'redo_document', 'export_audit_trail']);

/** How to open a document. */
export interface DocumentOpenOptions {
  /** Keep the macros of a macro-enabled package. Without this or `stripMacros`, a package with macros is refused. */
  allowMacros?: boolean;
  /** Remove the macros of a macro-enabled package. */
  stripMacros?: boolean;
  /** The Office schema version that every output is checked against. Default: `ASTRA_OFFICE_VERSION`, else Office2019. */
  officeVersion?: OfficeVersion;
  /** Options for the operation engine: a style guide for tables, callouts and charts, and the folder that image `filePath` reads may come from. */
  engine?: Pick<OperationEngineOptions, 'styleGuide' | 'allowedDir' | 'guideHeadingStyles'>;
  /**
   * Refuse every schema error in an output, including errors that the file had when it was opened. By default an output is refused only
   * when an edit added an error that the opened file did not have.
   */
  strictValidation?: boolean;
  /**
   * Record each `save(path)` in the history of the file (the `.astra` folder next to it), so that older versions can be read back. History is
   * never created unless this is set. It needs a file path: open from a path or give `save` one.
   */
  history?: boolean;
  /**
   * The author of tracked changes and comments that an operation does not name (default "ASTra", or the
   * ASTRA_AUTHOR environment variable). An operation's own `author` wins.
   */
  author?: string;
}

/** How to create a document. Everything is optional: no argument gives an empty document from the `blank` template. */
export interface DocumentCreateOptions extends DocumentOpenOptions {
  /**
   * A built-in template name, or the path of a Word file (`.docx`, `.dotx`, `.docm`, `.dotm`) that is used as the template: the new document keeps its styles,
   * margins and headers, Markdown is appended after its content, and `allowMacros` or `stripMacros` say what to do with macros (without one, a file with
   * macros is refused). The file is only read.
   */
  template?: TemplateName | (string & {});
  page?: NewPageOptions;
  /** Markdown to turn into headings, paragraphs, tables and lists. */
  markdown?: string;
  /**
   * The values of a Markdown template's variables. `template` is then a `.md` file: its front matter names what it is built on and the defaults, its
   * body uses them as `{{name}}`, and a variable without a value is left as a placeholder.
   */
  variables?: Record<string, string>;
  /** Options for the Markdown conversion (a style guide, `$` math, and others). */
  compose?: ComposeOptions;
}

/** What `save` reports. */
export interface SaveResult {
  path: string;
  bytes: number;
  /** The schema errors that the file already had when it was opened and that were left alone. 0 for a clean file. */
  toleratedErrors: number;
  /** The id of the history entry, when history is on. */
  commitId?: string;
  /** With a style guide given at open: what in the saved document does not follow it. Advice; the file is saved. */
  styleWarnings?: StyleWarning[];
}

/** What `Document.read` takes: the options of `inspect_document` (window, zoom, revisions and comments). */
export type ReadOptions = Pick<ReadDocumentOptions, 'fidelity' | 'sectionId' | 'maxTextLength' | 'offset' | 'limit' | 'aroundNode' | 'window' | 'maxTokens' | 'include' | 'reviewOffset' | 'reviewLimit' | 'revisionId' | 'commentId'>;

/** What `Document.validate` reports. */
export interface DocumentValidation {
  /** True when the document passes the Office schema. */
  valid: boolean;
  /** True when `save` and `toBuffer` would write it: valid, or invalid only in ways the file already was when it was opened. */
  savable: boolean;
  /** The schema errors found (up to a limit). */
  errors: ValidationError[];
  /** How many errors the opened file already had. */
  preExistingErrors: number;
  /** The errors that the edits added; empty when they added none. */
  introducedErrors: ValidationError[];
}

/** Shared by `replace`, `replaceText`, `addParagraph`, `addHeading` and `table`. */
export interface EditOptions {
  /** Record the edit as a tracked change. */
  trackChanges?: boolean;
  /** The author of a tracked change. */
  author?: string;
  /** Read the text as inline Markdown with `\\(formulas\\)`, as a table cell does. Without it the text is written as typed. */
  markdown?: boolean;
}

export interface ReplaceTextOptions extends EditOptions {
  /** Replace only this match (1 is the first). Without it, the first match in the paragraph is replaced. */
  occurrence?: number;
  /** Replace every match. */
  all?: boolean;
  /** Match case (default true). */
  matchCase?: boolean;
}

export interface InsertOptions extends EditOptions {
  /** The id of the node to insert next to. Default: the end of the document. */
  anchor?: string;
  /** Before or after the anchor (default after). */
  position?: 'before' | 'after';
}

/** The methods that build operations. `Document` runs them one at a time; a `DocumentTransaction` runs them inside a transaction. */
abstract class Editor {
  /** Applies a batch and throws `BatchError` when it does not apply. */
  protected abstract applyBatch(batch: BatchPayload): Promise<ExecutionResult>;
  abstract get ast(): DocumentAST;
  abstract get parser(): DocxParser;
  abstract search(query: string, options?: SearchOptions): Promise<SearchResult>;

  /** Runs operations as one atomic batch: when one fails, none is applied and a `BatchError` is thrown. */
  batch(operations: OperationInput[], options: Omit<BatchPayload, 'operations'> = {}): Promise<ExecutionResult> {
    return this.applyBatch({ ...options, operations });
  }

  /** Replaces the text of the node `target` (a paragraph, a heading or a table cell paragraph id). */
  replace(target: string, text: string, options: EditOptions = {}): Promise<ExecutionResult> {
    return this.batch([{ action: 'replace', target, text, ...options }]);
  }

  /**
   * Replaces `find` by `text` inside the node `target`, or in the whole document when `target` is omitted. A `find` that matches nothing is an error;
   * a `find` that matches several times in one paragraph needs `occurrence` or `all`.
   */
  replaceText(find: string, text: string, options: ReplaceTextOptions & { target?: string } = {}): Promise<ExecutionResult> {
    const { target, ...rest } = options;
    return this.batch([{ action: 'replace', target: target ?? 'document', find, text, ...rest }]);
  }

  /**
   * Inserts a paragraph. Returns the batch result, whose created ids are found by `inspect` or `ast`. With `style` the paragraph is inserted with that
   * paragraph style (a name such as `Heading 2` or an id), as part of the insertion: a tracked insert needs no separate formatting change.
   */
  addParagraph(text: string, options: InsertOptions & { style?: string } = {}): Promise<ExecutionResult> {
    const { anchor, position, style, ...rest } = options;
    const params = { ...((rest as { params?: Record<string, unknown> }).params ?? {}), ...(style === undefined ? {} : { style }) };
    return this.batch([
      { action: 'insert', type: 'paragraph', anchor: anchor ?? 'end', position: position ?? 'after', text, ...rest, ...(Object.keys(params).length > 0 ? { params } : {}) } as OperationInput,
    ]);
  }

  /** Inserts a heading of level 1 to 9 (a paragraph with the style `Heading <level>`). */
  addHeading(text: string, options: InsertOptions & { level?: number } = {}): Promise<ExecutionResult> {
    const level = options.level ?? 1;
    if (!Number.isInteger(level) || level < 1 || level > 9) {
      return Promise.reject(new AstraError('E_VALIDATION', `addHeading: level must be an integer from 1 to 9 (got ${String(options.level)}).`, 'Pass level 1 to 9.'));
    }
    const { level: _level, ...rest } = options;
    void _level;
    return this.addParagraph(text, { ...rest, style: `Heading ${level}` });
  }

  /** Inserts a table with a header row and body rows. */
  table(rows: Array<Array<string | string[]>>, options: InsertOptions & { headers?: Array<string | string[]> } = {}): Promise<ExecutionResult> {
    const { anchor, position, headers, ...rest } = options;
    return this.batch([
      { action: 'insert', type: 'table', anchor: anchor ?? 'end', position: position ?? 'after', ...(headers ? { headers } : {}), rows, ...rest } as OperationInput,
    ]);
  }

  /** Deletes the nodes `targets`. */
  delete(...targets: string[]): Promise<ExecutionResult> {
    if (targets.length === 0) return Promise.reject(new AstraError('E_VALIDATION', 'delete: no node id was given.', 'Pass the ids of the nodes to delete.'));
    return this.batch(targets.map((target) => ({ action: 'delete', target }) as OperationInput));
  }
}

/** The methods that a `transaction` callback may use. It is valid only while the callback runs. */
export class DocumentTransaction extends Editor {
  private active = true;

  /** @internal */
  constructor(
    private readonly owner: Document,
    private readonly run: (batch: BatchPayload) => Promise<ExecutionResult>,
  ) {
    super();
  }

  /** @internal */
  end(): void {
    this.active = false;
  }

  private check(): void {
    if (!this.active) throw new AstraError('E_STATE', 'The transaction has ended.', 'Use the transaction object only inside the callback that received it.');
  }

  protected async applyBatch(batch: BatchPayload): Promise<ExecutionResult> {
    this.check();
    return this.run(batch);
  }

  get ast(): DocumentAST {
    return this.owner.ast;
  }

  get parser(): DocxParser {
    return this.owner.parser;
  }

  search(query: string, options?: SearchOptions): Promise<SearchResult> {
    this.check();
    return searchDocument(this.owner.parser, this.owner.ast, query, options);
  }
}

function asAstraError(err: unknown, fallback: EngineErrorCode = 'E_VALIDATION'): Error {
  if (err instanceof AstraError || err instanceof OoxmlValidationError) return err;
  const message = err instanceof Error ? err.message : String(err);
  const own = (err as { code?: unknown } | null)?.code;
  const code: EngineErrorCode = typeof own === 'string' && isEngineErrorCode(own) ? own : (getEngineErrorCode(message) ?? fallback);
  const remedy = (err as { remedy?: unknown } | null)?.remedy;
  return new AstraError(code, message, typeof remedy === 'string' ? remedy : undefined, { cause: err });
}

/**
 * A Word document in memory.
 *
 * ```ts
 * const doc = await Document.open('contract.docx');
 * await doc.replaceText('Acme Corp', 'Globex Inc', { all: true });
 * await doc.save('contract-edited.docx');
 * doc.close();
 * ```
 *
 * **Concurrency.** The methods that read or change the document run one at a time, in the order they were called, so
 * `await Promise.all([doc.addParagraph('a'), doc.addParagraph('b')])` adds `a` and then `b`. `transaction(fn)` holds the document for the whole of `fn`,
 * and undoes every change when `fn` throws. Inside `fn` use the transaction object, not the document: a call on the document waits for the
 * transaction to end, so awaiting it inside `fn` never finishes.
 *
 * **Output.** `save`, `toBuffer` and `toPdf` check the file against the Office schema first and refuse an output that an edit made invalid
 * (`OoxmlValidationError`). A file that already had schema errors when it was opened can still be saved while an edit adds none; set
 * `strictValidation` to refuse every error.
 *
 * Nothing is written to disk except by `save` (and the PDF's temporary file). History (the `.astra` folder) is created only with `history: true`.
 */
/** What a document shares with a session store that works on it too. */
export interface DocumentSessionParts {
  parser: DocxParser;
  ast: DocumentAST;
  engine: OperationEngine;
  /** The edit counters: both sides read and write them. */
  state: { revision: number; savedRevision: number; lastWrittenSha256?: string; filePath?: string | null };
  /** The file the document was opened from or saved to, or `null` when it has none. This is where the shared state starts: after that `state.filePath` is the one that counts. */
  filePath: string | null;
  /** The bytes the document was opened from, or `null` for a document that was created and never saved. */
  originalBytes: Buffer | null;
  /** The session replaced the content of the document (a restore of the original): the document takes the new parts. */
  rebind(next: { parser?: DocxParser; ast?: DocumentAST; engine?: OperationEngine }): void;
}

export class Document extends Editor {
  private _parser: DocxParser;
  private _ast: DocumentAST;
  private engine: OperationEngine;
  private readonly options: DocumentOpenOptions;
  private readonly officeVersion: OfficeVersion;
  private readonly sourceBytes: Buffer | null;
  private baseline: ValidationBaseline | null | undefined;
  /**
   * The result of the Markdown conversion that `Document.create` ran when it was given `markdown`: its warnings, and the placeholders that
   * the Markdown left (`placeholdersRemaining`, such as the cover fields of a template) to fill with `replace`. Absent without `markdown`.
   */
  get composeResult(): ExecutionResult | undefined { return this.createdFrom; }
  private createdFrom: ExecutionResult | undefined;
  /** What `Document.create` has to say about the new document, such as the parts of a template file that a style guide changed. Empty otherwise. */
  get createWarnings(): readonly string[] { return this._parser.newDocumentWarnings; }
  /** The file of the document lives in the shared state, so a session that saves it elsewhere (`save_document` with an outPath) moves it for the host too. */
  private get filePath(): string | null { return this.state.filePath ?? null; }
  private set filePath(value: string | null) { this.state.filePath = value; }
  private tail: Promise<unknown> = Promise.resolve();
  private isClosed = false;
  private closing: Promise<void> | null = null;
  /** The edit counters. An agent toolkit that works on this document through its session store shares this object, so both see the same revision. */
  private readonly state: { revision: number; savedRevision: number; lastWrittenSha256?: string; filePath?: string | null };
  private get revision(): number { return this.state.revision; }
  private set revision(value: number) { this.state.revision = value; }
  private get savedRevision(): number { return this.state.savedRevision; }
  private set savedRevision(value: number) { this.state.savedRevision = value; }
  private historyOpen: { xml: string; extras: Record<string, Buffer> } | null = null;
  /** The file whose history this document records into, once it has recorded a save. */
  private historyDest: string | null = null;
  private historyOpenWithoutSource = false;

  private constructor(parser: DocxParser, ast: DocumentAST, filePath: string | null, sourceBytes: Buffer | null, options: DocumentOpenOptions, shared?: Omit<DocumentSessionParts, 'rebind'>) {
    if (options.author !== undefined && (typeof options.author !== 'string' || options.author.trim() === '' || options.author.length > 128)) {
      throw new AstraError('E_VALIDATION', 'author must be a name of 1 to 128 characters.', 'Pass author: "Your Name", or leave it out.');
    }
    super();
    this._parser = parser;
    this._ast = ast;
    this.options = options;
    this.sourceBytes = sourceBytes;
    this.officeVersion = resolveOfficeVersion(options.officeVersion);
    this.engine = shared?.engine ?? new OperationEngine(ast, parser, options.engine);
    this.state = shared?.state ?? { revision: 0, savedRevision: 0 };
    if (this.state.filePath === undefined) this.state.filePath = filePath;
    // What the file held when it was opened: `save` compares it with the disk before it writes over that file.
    if (filePath !== null && sourceBytes !== null && this.state.lastWrittenSha256 === undefined) this.state.lastWrittenSha256 = createHash('sha256').update(sourceBytes).digest('hex');
    if (options.history) this.historyOpen = { xml: parser.readDocumentXml(), extras: this.trackedExtras() };
  }

  /**
   * Opens a document from a file path or from its bytes. It throws `AstraError` when the bytes are not a .docx package, or when the package holds macros and neither
   * `allowMacros` nor `stripMacros` is set.
   */
  static async open(source: string | Buffer | Uint8Array, options: DocumentOpenOptions = {}): Promise<Document> {
    try {
      const filePath = typeof source === 'string' ? path.resolve(source) : null;
      // The file is read once: the parser and the copy that `save` compares against are made from the same bytes.
      const original = filePath !== null ? readDocxFileBuffer(filePath) : Buffer.from(source as Buffer | Uint8Array);
      const parser = new DocxParser(original, options);
      const ast = await parser.getAST();
      return new Document(parser, ast, filePath, original, options);
    } catch (err) {
      throw asAstraError(err);
    }
  }

  /** Creates a document from a template (default `blank`), and from Markdown when `markdown` is given. */
  static async create(options: DocumentCreateOptions = {}): Promise<Document> {
    try {
      let template = options.template ?? 'blank';
      let markdown = options.markdown;
      let compose = options.compose;
      if (isMarkdownTemplateRef(template)) {
        if (markdown !== undefined) {
          throw new AstraError('E_VALIDATION', 'A Markdown template brings its own Markdown.', 'Leave markdown out, and compose more into the document afterwards.');
        }
        const roots = [compose?.allowedDir, ...(compose?.moreAllowedDirs ?? [])].filter((folder): folder is string => folder !== undefined);
        const loaded = loadMarkdownTemplate(template, options.variables, roots, { dollarMath: compose?.dollarMath });
        const guide = compose?.styleGuide ?? guideOfTemplate(loaded);
        template = loaded.template;
        markdown = loaded.markdown;
        compose = {
          ...compose,
          allowedDir: loaded.folder,
          ...(roots.length > 0 ? { moreAllowedDirs: roots } : {}),
          ...(guide !== undefined ? { styleGuide: guide } : {}),
          templateVariables: loaded,
        };
      } else if (options.variables !== undefined && Object.keys(options.variables).length > 0) {
        throw new AstraError('E_VALIDATION', 'variables are the values of a Markdown template.', 'Pass template as the path of a .md file, or fill placeholders after creating.');
      }
      const parser = isTemplateFileRef(template)
        ? DocxParser.createFromTemplateFile(readDocxFileBuffer(path.resolve(template)), {
            ...(options.allowMacros === true ? { allowMacros: true } : {}),
            ...(options.stripMacros === true ? { stripMacros: true } : {}),
            ...(options.page ? { page: options.page } : {}),
            ...(options.author !== undefined ? { author: options.author } : {}),
            ...(compose?.styleGuide !== undefined && compose.styleGuide !== 'legacy' ? { guide: compose.styleGuide } : {}),
          })
        : DocxParser.createNewDocument(template, {
            ...(options.page ? { page: options.page } : {}),
            ...(compose?.styleGuide !== undefined && compose.styleGuide !== 'legacy' ? { guide: compose.styleGuide } : {}),
          });
      let composed: ExecutionResult | undefined;
      if (markdown !== undefined) {
        composed = await composeDocument(parser, markdown, compose);
        if (!composed.success) {
          const first = composed.errors?.[0];
          throw new AstraError('E_VALIDATION', `The Markdown could not be converted: ${first ? JSON.stringify(first) : 'unknown error'}`, 'Fix the Markdown or use batch operations.');
        }
      }
      const ast = await parser.getAST();
      const document = new Document(parser, ast, null, null, options);
      document.createdFrom = composed;
      return document;
    } catch (err) {
      throw asAstraError(err);
    }
  }

  /**
   * The parts that a session store needs to work on this same document: the parser, the tree and the engine, and the edit counters. The document and the
   * session then edit one tree, so what an agent does through the tools is what `read`, `save` and `isDirty` of this document see.
   * @internal
   */
  sessionParts(): DocumentSessionParts {
    return {
      parser: this._parser, ast: this._ast, engine: this.engine, state: this.state, filePath: this.filePath, originalBytes: this.sourceBytes,
      rebind: (next) => {
        if (next.parser) this._parser = next.parser;
        if (next.ast) this._ast = next.ast;
        if (next.engine) this.engine = next.engine;
        this.baseline = undefined;
      },
    };
  }

  /**
   * A `Document` over the parts of a session (see `sessionParts`): the tree, the parser and the engine are shared, not copied.
   * @internal
   */
  static fromSessionParts(parts: Omit<DocumentSessionParts, 'rebind'>): Document {
    return new Document(parts.parser, parts.ast, parts.filePath, parts.originalBytes, {}, parts);
  }

  /** The document tree. It changes in place as edits apply; read it between calls, not during one. */
  get ast(): DocumentAST {
    return this._ast;
  }

  /** The parser that holds the package. Use it for what the methods do not cover; edits made through it bypass the bookkeeping of this class. */
  get parser(): DocxParser {
    return this._parser;
  }

  /** The file path the document was opened from or last saved to, or `null`. */
  get path(): string | null {
    return this.filePath;
  }

  /** True when the document changed since it was opened or last saved, and for a created document that was never saved (it has no file yet). */
  get isDirty(): boolean {
    return this.revision !== this.savedRevision || (this.filePath === null && this.sourceBytes === null);
  }

  get closed(): boolean {
    return this.isClosed;
  }

  /** Runs `fn` after every call that came before it. A failure of `fn` does not stop the calls that come after. */
  private enqueue<T>(fn: () => Promise<T>): Promise<T> {
    const result = this.tail.then(() => {
      this.assertOpen();
      return fn();
    });
    this.tail = result.then(
      () => undefined,
      () => undefined,
    );
    return result;
  }

  private assertOpen(): void {
    if (this.isClosed) throw new AstraError('E_STATE', 'The document is closed.', 'Open the document again.');
  }

  private async execute(batch: BatchPayload): Promise<ExecutionResult> {
    // The same strict gate as the MCP server, the worker and the agent toolkit: an unknown field or a wrong shape fails the whole batch before anything runs.
    let operations: BatchPayload['operations'];
    try {
      operations = validateOperationsStrict(batch.operations).operations as BatchPayload['operations'];
    } catch (err) {
      let message = err instanceof Error ? err.message : String(err);
      // The same hints as the CLI and MCP give: the action or key that was meant, in place of the general remedy.
      const issues = (err as { issues?: OperationIssue[] }).issues ?? [];
      const hint = operationIssueRemedy(batch.operations, issues);
      if (hint) message = `${message.split(' Remedy:')[0]} Remedy: ${hint}`;
      const at = issues[0]?.path[1];
      throw new BatchError({
        success: false,
        appliedCount: 0,
        errors: [{ operationIndex: typeof at === 'number' ? at : 0, error: message }],
        rollbackTriggered: false,
        createdByOperation: [],
        skippedIds: [],
        warnings: [],
        revisionsPending: 0,
        possiblyStaleBodyRefs: [],
      } as ExecutionResult);
    }
    // Set before every batch: a rollback reads the document again, which would bring back the default.
    if (this.options.author) this._ast.settings.defaultAuthor = this.options.author;
    let result: ExecutionResult;
    try {
      result = await this.engine.executeBatch({ ...batch, operations });
    } catch (err) {
      throw asAstraError(err);
    }
    if (!result.success) throw new BatchError(result);
    if (!result.dryRun && result.appliedCount > 0) this.revision += 1;
    return result;
  }

  protected applyBatch(batch: BatchPayload): Promise<ExecutionResult> {
    return this.enqueue(() => this.execute(batch));
  }

  /**
   * Runs `fn` as one unit: its edits are applied in order, and when `fn` throws (or a batch in it fails) every change that `fn` made is undone and the
   * error is thrown again. Other calls on the document wait until it ends.
   */
  transaction<T>(fn: (tx: DocumentTransaction) => Promise<T>): Promise<T> {
    return this.enqueue(async () => {
      const snapshot = this._parser.createAtomicSnapshot('transaction');
      // The ids and versions of the blocks, so a rollback gives them back: ids a caller holds keep working.
      const identity = cloneAST(this._ast);
      const revision = this.revision;
      const tx = new DocumentTransaction(this, (batch) => this.execute(batch));
      try {
        return await fn(tx);
      } catch (err) {
        this._parser.restoreAtomicSnapshot(snapshot);
        await refreshAstInPlace(this._ast, this._parser, { carryIdentityFrom: identity });
        this.revision = revision;
        throw err;
      } finally {
        tx.end();
      }
    });
  }

  /**
   * The document as compact text for a reader that pays by the token: one row per paragraph, heading, table and so on, each with the id that an edit uses.
   * `fidelity` is `outline` (headings only), `compact`, `standard` (the default) or `full`; `sectionId` limits the text to one section.
   */
  inspect(options: { fidelity?: 'outline' | 'compact' | 'standard' | 'full'; sectionId?: string; maxTextLength?: number } = {}): Promise<string> {
    return this.enqueue(async () => {
      const toon = new ToonGenerator();
      const request: ToonRequest = { fidelity: options.fidelity ?? 'standard', ...(options.sectionId ? { sectionId: options.sectionId } : {}), ...(options.maxTextLength ? { maxTextLength: options.maxTextLength } : {}) };
      return withSectionList(toon.renderToonText(toon.toon(this._ast, request)), this._ast.sections);
    });
  }

  /** Searches the whole document: body, table cells, headers, footers, notes, charts, equations and, when asked, comments. */
  search(query: string, options?: SearchOptions): Promise<SearchResult> {
    return this.enqueue(() => searchDocument(this._parser, this._ast, query, options));
  }

  /**
   * Reads the document as the MCP tool `inspect_document` does: a window of nodes (`offset`/`limit`, or `aroundNode` with `window`), cut at
   * `maxTokens`, and with `include: ['revisions', 'comments']` the tracked changes and comment threads (paged with `reviewOffset`/`reviewLimit`,
   * or one of them by `revisionId`/`commentId`). The text is in `toonText`. Throws `AstraError` E_VALIDATION for a bad option.
   */
  read(options: ReadOptions = {}): Promise<ReturnType<typeof readDocument>> {
    return this.enqueue(async () => {
      const windowingRequested = ['offset', 'limit', 'aroundNode', 'window', 'maxTokens'].some((k) => (options as Record<string, unknown>)[k] !== undefined);
      try {
        return readDocument(this._parser, this._ast, { ...options, windowingRequested, label: 'read', toon: new ToonGenerator() });
      } catch (err) {
        throw asAstraError(err, 'E_VALIDATION');
      }
    });
  }

  /** The tracked changes of the whole package (body, headers, footers, notes), a page at a time, or one of them in full with `id`. */
  async listRevisions(options: { offset?: number; limit?: number; id?: number } = {}): Promise<unknown> {
    const read = await this.read({ fidelity: 'outline', include: ['revisions'], ...(options.offset !== undefined ? { reviewOffset: options.offset } : {}), ...(options.limit !== undefined ? { reviewLimit: options.limit } : {}), ...(options.id !== undefined ? { revisionId: options.id } : {}) });
    return read.revisions;
  }

  /** The comment threads, a page at a time, or one thread in full with `id`. */
  async listComments(options: { offset?: number; limit?: number; id?: number } = {}): Promise<unknown> {
    const read = await this.read({ fidelity: 'outline', include: ['comments'], ...(options.offset !== undefined ? { reviewOffset: options.offset } : {}), ...(options.limit !== undefined ? { reviewLimit: options.limit } : {}), ...(options.id !== undefined ? { commentId: options.id } : {}) });
    return read.comments;
  }

  /**
   * Adds content written in Markdown, as the MCP tool `compose_document` does: at the end, or against `anchor` (a node id, `start` or `end`) with
   * `position` before or after it. A blank new document has its two placeholder paragraphs removed once the content is in. Nothing is applied when
   * the Markdown has a mistake: it throws `AstraError` E_VALIDATION with the line and a remedy.
   */
  compose(markdown: string, options: Omit<ComposeOptions, 'chunkSize' | 'idPrefix' | 'styleGuide'> = {}): Promise<ExecutionResult> {
    return this.enqueue(async () => {
      const snapshot = this._parser.createAtomicSnapshot('compose');
      const identity = cloneAST(this._ast);
      const revision = this.revision;
      let result: ExecutionResult;
      try {
        result = await composeDocument(this._parser, markdown, options);
      } catch (err) {
        this._parser.restoreAtomicSnapshot(snapshot);
        await refreshAstInPlace(this._ast, this._parser, { carryIdentityFrom: identity });
        this.revision = revision;
        throw asAstraError(err, 'E_VALIDATION');
      }
      if (!result.success) {
        this._parser.restoreAtomicSnapshot(snapshot);
        await refreshAstInPlace(this._ast, this._parser, { carryIdentityFrom: identity });
        this.revision = revision;
        throw new BatchError(result);
      }
      await refreshAstInPlace(this._ast, this._parser, { earlier: identity });
      this.revision += 1;
      return result;
    });
  }

  /** The counts that `astra stats` and the MCP tool `get_stats` give: words, paragraphs, tables, callouts, images and an estimate of the pages. */
  stats(): Promise<DocStats & { pageTerms: ReturnType<typeof roundedPageTerms> }> {
    return this.enqueue(async () => {
      const stats = computeDocStats(this._ast);
      return { ...stats, pageTerms: roundedPageTerms(stats.pageTerms) };
    });
  }

  /**
   * Removes what a document carries without showing: edit-session ids, author names, metadata and picture data. Tracked changes, comments
   * and macros are removed or kept as `choices` says (`profile: 'recipient'` accepts the changes and removes the rest); a document that
   * holds some and no choice is refused with `E_NEEDS_CHOICE`, unchanged. The text a reader sees changes only with `redactPii`.
   * It changes this document, as the tool `sanitize_document` does. `sanitizedCopy` gives a cleaned copy and leaves it alone.
   */
  sanitize(choices?: SanitizeChoices): Promise<SanitizeOutcome> {
    return this.enqueue(async () => {
      const { buffer, report } = sanitizeDocxBuffer(this._parser.rezip(), choices);
      const parts = new Map<string, Buffer>();
      for (const entry of new AdmZip(buffer).getEntries()) if (!entry.isDirectory) parts.set(entry.entryName, Buffer.from(entry.getData()));
      this._parser.restorePackageSnapshot(parts);
      await refreshAstInPlace(this._ast, this._parser);
      this.revision += 1;
      // The versions that history keeps were made before this run.
      const historyRetained = this.filePath !== null && (await getHistory(this.filePath).then((entries) => entries.length > 0, () => false));
      return { ...report, historyRetained };
    });
  }

  /**
   * Repairs what the engine can repair in the document (the supported rules of `astra normalize`). When the result still fails the Office schema, the
   * document is put back as it was and `AstraError` E_VALIDATION says so. Returns the rules that changed something.
   */
  normalize(): Promise<{ normalized: string[]; remaining: number; rolledBack: { rule: string; reason: string }[] }> {
    return this.enqueue(async () => {
      const before = this._parser.capturePackageSnapshot();
      const held = cloneAST(this._ast);
      const rezipped = this._parser.rezip();
      const repair = await repairDocxBuffer(rezipped, { officeVersion: this.officeVersion });
      if (repair.normalized.length > 0) {
        const parts = new Map<string, Buffer>();
        for (const entry of new AdmZip(repair.buffer).getEntries()) if (!entry.isDirectory) parts.set(entry.entryName, Buffer.from(entry.getData()));
        this._parser.restorePackageSnapshot(parts);
        await refreshAstInPlace(this._ast, this._parser);
        const check = await validateDocxBuffer(this._parser.rezip(), { maxErrors: BASELINE_MAX_ERRORS, officeVersion: this.officeVersion });
        if (!check.ok && judgeAgainstBaseline(check, await this.baselineOfOpenFile()).kind !== 'tolerated') {
          this._parser.restorePackageSnapshot(before);
          await refreshAstInPlace(this._ast, this._parser, { earlier: held });
          throw new AstraError('E_VALIDATION', 'The repairs left the document invalid, so it was put back as it was.', 'Fix the errors that validate() lists by hand.');
        }
        this.revision += 1;
      }
      return { normalized: repair.normalized, remaining: repair.remaining, rolledBack: repair.rolledBack };
    });
  }

  /**
   * The document as Markdown. `view` is `final` (the default: the tracked changes are accepted) or `original` (they are rejected). The document is not
   * changed.
   */
  toMarkdown(options: { view?: ExportView } = {}): Promise<string> {
    return this.enqueue(async () => {
      this._parser.rezip(); // writes the edits into the package, which exportView reads to find the tracked changes
      const shown = await exportView(this._parser, this._ast, options.view);
      return convertAstToMarkdown(shown.ast, shown.parser);
    });
  }

  /** The document as HTML. `view` is `final` (the default: the tracked changes are accepted) or `original` (they are rejected). */
  toHtml(options: { view?: ExportView } = {}): Promise<string> {
    return this.enqueue(async () => {
      this._parser.rezip();
      const shown = await exportView(this._parser, this._ast, options.view);
      return convertAstToHtml(shown.ast, 'Document', shown.parser);
    });
  }

  /**
   * Checks the document against the Office schema without writing it. Unlike `toBuffer`, it does not throw for an invalid document: it says
   * whether it is valid, whether `save` would write it, and which errors the edits added.
   */
  validate(): Promise<DocumentValidation> {
    return this.enqueue(async () => {
      let bytes: Buffer;
      try {
        bytes = this._parser.rezip();
      } catch (err) {
        throw asAstraError(err);
      }
      const result: ValidationResult = await validateDocxBuffer(bytes, { maxErrors: BASELINE_MAX_ERRORS, officeVersion: this.officeVersion });
      const errors = result.errors ?? [];
      if (result.ok) return { valid: true, savable: true, errors: [], preExistingErrors: 0, introducedErrors: [] };
      const verdict = judgeAgainstBaseline(result, await this.baselineOfOpenFile());
      const preExistingErrors = verdict.kind === 'tolerated' || verdict.kind === 'introduced' ? verdict.preExisting : 0;
      const introducedErrors = verdict.kind === 'introduced' ? (verdict.introduced as unknown as ValidationError[]) : verdict.kind === 'tolerated' ? [] : errors;
      const savable = verdict.kind === 'tolerated' && !this.options.strictValidation;
      return { valid: false, savable, errors, preExistingErrors, introducedErrors };
    });
  }

  /** The style problems of the document against a style guide (the guide given at open, or `guide`). */
  lintStyle(guide?: Parameters<typeof lintDocumentStyle>[1]): Promise<StyleWarning[]> {
    return this.enqueue(async () => this.styleFindings(guide ?? this.options.engine?.styleGuide));
  }

  private styleFindings(guide: Parameters<typeof lintDocumentStyle>[1]): StyleWarning[] {
    return lintDocumentStyle(
      this._ast,
      guide,
      chartXmlGetterForAst(this._ast, (part) => {
        try {
          return this._parser.getZipAdapter().readTextOrNull(part);
        } catch {
          return undefined;
        }
      }),
    );
  }

  /** A cleaned copy of the document, by the same rule as `sanitize`. The document itself is not changed. */
  sanitizedCopy(choices?: SanitizeChoices): Promise<{ buffer: Buffer; report: SanitizeOutcome }> {
    return this.enqueue(async () => sanitizeDocxBuffer(this._parser.rezip(), choices));
  }

  /** The schema errors that the original file had, taken once and only when an output needs the comparison. */
  private async baselineOfOpenFile(): Promise<ValidationBaseline | null> {
    if (this.baseline !== undefined) return this.baseline;
    if (this.sourceBytes === null) {
      this.baseline = null;
      return null;
    }
    const result = await validateDocxBuffer(this.sourceBytes, { maxErrors: BASELINE_MAX_ERRORS, officeVersion: this.officeVersion });
    this.baseline = buildBaseline(result);
    return this.baseline;
  }

  /** The package as bytes, checked against the Office schema. Throws `OoxmlValidationError` when an edit made the file invalid. */
  private async checkedBytes(): Promise<{ bytes: Buffer; tolerated: number }> {
    let bytes: Buffer;
    try {
      bytes = this._parser.rezip();
    } catch (err) {
      throw asAstraError(err);
    }
    const result: ValidationResult = await validateDocxBuffer(bytes, { maxErrors: BASELINE_MAX_ERRORS, officeVersion: this.officeVersion });
    if (result.ok) return { bytes, tolerated: 0 };
    const errors = result.errors ?? [];
    if (this.options.strictValidation) throw new OoxmlValidationError(errors, 'Document output');
    const verdict = judgeAgainstBaseline(result, await this.baselineOfOpenFile());
    if (verdict.kind === 'tolerated') return { bytes, tolerated: errors.length };
    throw new OoxmlValidationError(
      verdict.kind === 'introduced' ? (verdict.introduced as unknown as ValidationError[]) : errors,
      'Document output',
    );
  }

  /** The document as .docx bytes, checked against the Office schema. */
  toBuffer(): Promise<Buffer> {
    return this.enqueue(async () => (await this.checkedBytes()).bytes);
  }

  /**
   * Writes the document to `target` (default: the path it was opened from) after checking it. The write is atomic: the file is replaced whole or
   * not at all. With `history: true` the save is recorded in the history of the file.
   *
   * When the document's own file changed on disk after it was opened or last saved, the save is refused (`E_CONFLICT`) and nothing is written.
   * `overwrite: true` replaces the file anyway; with `history: true` what it replaced is one version back. The file is not locked, so a change made in the instant of the write is not seen.
   */
  save(target?: string, options: { overwrite?: boolean } = {}): Promise<SaveResult> {
    return this.enqueue(async () => {
      const dest = target !== undefined ? path.resolve(target) : this.filePath;
      if (dest === null) {
        throw new AstraError('E_STATE', 'The document has no file path to save to.', 'Pass a path: doc.save("out.docx").');
      }
      const { bytes, tolerated } = await this.checkedBytes();
      if (options.overwrite !== true && this.filePath !== null && (await isSameFile(dest, this.filePath))) {
        await assertFileUnchanged(dest, this.state.lastWrittenSha256, 'save',
          'Open the file again to work on the new content, save to another path, or call save(path, { overwrite: true }) to replace it with this document.').catch((err: unknown) => {
          throw asAstraError(err, 'E_IO');
        });
      }
      // What `overwrite` replaces is recorded before the write, after the state the document was opened in, so that it is one version back.
      // When it cannot be recorded, nothing is written.
      if (options.overwrite === true && this.options.history) {
        try {
          await this.prepareHistory(dest);
          await (await import('../tool-layer/lib/session-store.js')).keepReplacedVersion(dest, 'save');
        } catch (err) {
          throw asAstraError(err, 'E_IO');
        }
      }
      let commitId: string | undefined;
      try {
        await fsp.mkdir(path.dirname(dest), { recursive: true });
        await atomicWriteFile(dest, bytes);
        // A tool of the session (`restoreOriginal`) refuses a file that it did not write itself: tell it what this save wrote.
        this.state.lastWrittenSha256 = createHash('sha256').update(bytes).digest('hex');
        if (this.options.history) commitId = await this.record(dest);
      } catch (err) {
        throw asAstraError(err, 'E_IO');
      }
      this.filePath = dest;
      this.savedRevision = this.revision;
      // Advice only, as the save tool gives it: with a style guide, what does not follow it.
      const styleWarnings = this.options.engine?.styleGuide !== undefined ? this.styleFindings(this.options.engine.styleGuide) : undefined;
      return { path: dest, bytes: bytes.length, toleratedErrors: tolerated, ...(commitId ? { commitId } : {}), ...(styleWarnings?.length ? { styleWarnings } : {}) };
    });
  }

  private trackedExtras(): Record<string, Buffer> {
    const extras: Record<string, Buffer> = {};
    for (const [name, data] of this._parser.capturePackageSnapshot()) if (isTrackedPackageFile(name)) extras[name] = data;
    return extras;
  }

  /** Records the saved state in the history of `dest`: the first save also records the state the document was opened in. */
  private async record(dest: string): Promise<string> {
    await this.prepareHistory(dest);
    const oid = await commitChange(dest, this._parser.readDocumentXml(), 'Saved with the SDK', this.trackedExtras(), undefined, this.historyAuthor());
    this.historyDest = dest;
    return oid;
  }

  /** Starts the history of `dest`, or adds to it the state the document was opened in, once. */
  private async prepareHistory(dest: string): Promise<void> {
    if (this.historyOpen === null && this.historyDest !== null && dest !== this.historyDest && !fs.existsSync(path.join(getRepoDir(dest), '.git'))) {
      // Saved to another file: that file has no history yet, so its history starts with the state saved there. The bytes the document was opened from belong to the first file.
      this.historyOpen = { xml: this._parser.readDocumentXml(), extras: this.trackedExtras() };
      this.historyOpenWithoutSource = true;
    }
    if (this.historyOpen !== null) {
      const repoDir = getRepoDir(dest);
      if (fs.existsSync(path.join(repoDir, '.git'))) {
        // The file already has history (an earlier session, or an earlier run of the same program): keep it, and
        // record the state the document was opened in when it differs, so a change made outside ASTra is a step of
        // its own.
        await assertGitHistoryReady(repoDir);
        await commitStateIfDiffersFromHead(dest, this.historyOpen.xml, 'Opened with the SDK', this.historyOpen.extras, this.historyAuthor());
      } else {
        await initAstraRepo(dest, this.historyOpen.xml, this.historyOpen.extras, this.historyOpenWithoutSource ? undefined : (this.sourceBytes ?? undefined), this.historyAuthor());
      }
      this.historyOpen = null;
      this.historyOpenWithoutSource = false;
    }
  }

  /**
   * The document as a PDF, made by Word (Windows) or LibreOffice, from the checked bytes. Throws `AstraError` with code `E_DEPENDENCY` when
   * neither is installed, and `E_RENDER` when the one that runs fails or does not finish within `timeoutMs`.
   */
  toPdf(options?: PdfExportOptions): Promise<{ pdf: Buffer; conversion: PdfConversionResult }> {
    return this.enqueue(async () => {
      const { bytes } = await this.checkedBytes();
      const dir = secureMkdtemp('astra-pdf-');
      try {
        const out = path.join(dir, 'document.pdf');
        const conversion = await convertDocxToPdfDetailed(bytes, out, options);
        return { pdf: await fsp.readFile(conversion.path), conversion };
      } catch (err) {
        throw asAstraError(err, 'E_DEPENDENCY');
      } finally {
        await fsp.rm(dir, { recursive: true, force: true });
      }
    });
  }

  /**
   * Exports the document with every option of the `export_document` tool: `format` is `html`, `markdown` (or `md`) or `pdf`. Without `outPath` the result
   * holds the text in `content` (Markdown and HTML); with it the file is written and the result names it, with the image files of a Markdown export
   * (`imageMode: 'file'`, `assetPrefix`). `toMarkdown`, `toHtml` and `toPdf` are the short forms.
   */
  export(options: {
    format: 'html' | 'markdown' | 'md' | 'pdf';
    outPath?: string;
    imageMode?: 'file' | 'embed';
    view?: 'final' | 'original';
    assetPrefix?: string;
    tagged_pdf?: boolean;
    tagged?: boolean;
    strict?: boolean;
    renderer?: 'auto' | 'word' | 'libreoffice';
    allowNetworkReferences?: boolean;
    showMarkup?: boolean;
    requireVerifiedToc?: boolean;
  }): Promise<Record<string, unknown>> {
    return this.tool('export_document', options);
  }

  /** Runs a tool of the MCP server on this document and returns its result: the same code that `astra mcp`, the agent toolkit and the Python SDK run. */
  /** The author of the versions this object records: the `author` option, else the one the session was given. */
  private historyAuthor(): string | undefined {
    return this.options.author || chosenAuthor(this._ast.settings.defaultAuthor);
  }

  private tool(name: string, params: Record<string, unknown> = {}): Promise<Record<string, unknown>> {
    return this.enqueue(async () => {
      this.refuseWithoutHistory(name);
      return (await import('../tool-layer/document-tools.js')).runDocumentTool(this, name, params);
    });
  }

  /** Going back needs versions to go back to. Without `history: true` this class records none, so "save first" would never help. */
  private refuseWithoutHistory(name: string): void {
    if (this.options.history === true || !NEEDS_VERSIONS.has(name)) return;
    if (this.filePath !== null && fs.existsSync(path.join(getRepoDir(this.filePath), '.git'))) return;
    throw new AstraError('E_NOT_FOUND', 'This document keeps no history.', 'Open or create it with history: true. From then on each save is a version you can go back to.');
  }

  /**
   * The saved versions of the file, newest first: each with its id (`commitId`), message, author, time, and the nodes it touched. The history of a file is kept
   * next to it (`.astra/`), so the document needs a path and a first save; open it with `history: true` to have every save of this class recorded.
   */
  history(options: { limit?: number; offset?: number } = {}): Promise<Record<string, unknown>> {
    return this.tool('get_document_history', options);
  }

  /** What `revert` would change, with nothing changed: `steps` back from now, or to the version `commitId`. */
  previewRevert(options: { steps?: number; commitId?: string } = {}): Promise<Record<string, unknown>> {
    return this.tool('preview_revert', options);
  }

  /**
   * Returns the document to an earlier saved version (`steps` back, or the version `commitId`) and records the return as a new version, so the
   * revert can be undone with `redo`. A document with unsaved edits is refused unless `discardUnsaved` is true.
   */
  revert(options: { steps?: number; commitId?: string; discardUnsaved?: boolean; overwrite?: boolean; message?: string; author?: string; reason?: string } = {}): Promise<Record<string, unknown>> {
    return this.tool('revert_document', options);
  }

  /** Undoes the last `revert`: the document returns to the state it had before it. */
  redo(options: { overwrite?: boolean; message?: string; author?: string; reason?: string } = {}): Promise<Record<string, unknown>> {
    return this.tool('redo_document', options);
  }

  /** Writes the file exactly as it was when ASTra first saw it to `outPath`, when the history kept it. `overwrite: true` replaces a file that is there. */
  exportOriginal(outPath: string, options: { overwrite?: boolean } = {}): Promise<Record<string, unknown>> {
    return this.tool('export_original_document', { ...options, outPath });
  }

  /**
   * Replaces the working file with the exact original and records that as a new version. Unsaved edits are refused unless `discard` is true, and so is a
   * file that was changed outside ASTra since its last recorded version.
   */
  restoreOriginal(options: { discard?: boolean } = {}): Promise<Record<string, unknown>> {
    return this.tool('restore_original_document', options);
  }

  /**
   * The layout of the document: a telemetry of the pages (a wireframe, margins, defects) and, with `withVisual: true`, an image for each page, rendered
   * by Word or LibreOffice and written to `outputDir` or a folder of the system. It shows the live state, including unsaved edits. `pages` lists the page
   * numbers to render (1 based); `showMarkup: true` draws tracked changes.
   */
  visualInspect(options: {
    pages?: (number | string)[];
    withVisual?: boolean;
    format?: 'png' | 'jpeg';
    jpegQuality?: number;
    dpi?: number;
    outputDir?: string;
    renderer?: 'auto' | 'word' | 'libreoffice';
    pdfToImage?: 'auto' | 'windows' | 'poppler';
    allowNetworkReferences?: boolean;
    showMarkup?: boolean;
  } = {}): Promise<Record<string, unknown>> {
    return this.tool('visual_inspect', options);
  }

  /** Reads the Markdown file `path` into the document, as `compose` does for a string (the tool `import_document`): `allowedDir` is the folder of the images it names. */
  importFile(path: string, options: { allowedDir?: string; styleGuide?: string; dollarMath?: boolean; body?: 'replace' } = {}): Promise<Record<string, unknown>> {
    return this.tool('import_document', { ...options, path });
  }

  /** The fields, operations and examples of one action of `batch` (`describe_operation`). */
  static describeOperation(action: string): Record<string, unknown> {
    return describeOperation(action);
  }

  /**
   * Closes the document after the calls that are already waiting have finished. Later calls throw `AstraError` with code `E_STATE`. Closing twice is
   * allowed. Unsaved edits are dropped: save first.
   */
  async close(): Promise<void> {
    if (this.isClosed) return;
    // Calls that arrive together share one close: the second would otherwise find the document closed by the first and throw.
    this.closing ??= this.enqueue(async () => {
      this.isClosed = true;
    });
    await this.closing;
  }
}
