/**
 * Parity of the MCP tools and the command line (row 58). Every option of every MCP tool is in the table below, either with the CLI
 * command and flag that does the same, or as `mcpOnly` with the reason. The test fails when
 *  - an MCP tool or option is not in the table (a new option needs a decision: add the flag, or say why it has none),
 *  - the table names a flag that the usage text of the command does not list, or
 *  - the table names a tool or option that no longer exists.
 */
import { describe, it, expect } from 'vitest';
import { z } from 'zod';
import { getToolDefinitions } from '../../packages/engine/src/tool-layer/lib/mcp/schema-dump';
import { commandHelpText } from '../../packages/cli/src/cli/usage';

type Equivalent = { cli: string } | { mcpOnly: string };
/** `command --flag` (a flag of the command), `command <arg>` (a positional argument) or `command` (the command is the option). */
const SESSION = { mcpOnly: 'The id of an MCP session. A command opens, edits and saves the file by itself.' } as const;
const SESSION_STATE = (what: string) => ({ mcpOnly: `${what} The CLI has no session: each command reads the file and writes it.` });

const TABLE: Record<string, Record<string, Equivalent>> = {
  open_document: {
    path: { cli: 'inspect <docx>' },
    sessionId: SESSION,
    summaryOnly: { cli: 'inspect --outline' },
    allowMacros: { cli: 'inspect --allow-macros' },
    stripMacros: { cli: 'inspect --strip-macros' },
    author: { cli: 'batch --author' },
    validationTimeoutMs: { mcpOnly: 'The time the validator may take on opening. A command validates once, when it writes, and the process limit is the shell\'s.' },
  },
  inspect_document: {
    sessionId: SESSION,
    fidelity: { cli: 'inspect --fidelity' },
    sectionId: { cli: 'inspect --section' },
    maxTextLength: { cli: 'inspect --max-text' },
    offset: { cli: 'inspect --offset' },
    limit: { cli: 'inspect --limit' },
    aroundNode: { cli: 'inspect --around' },
    window: { cli: 'inspect --window' },
    maxTokens: { cli: 'inspect --max-tokens' },
    include: { cli: 'inspect --include' },
    reviewOffset: { cli: 'inspect --review-offset' },
    reviewLimit: { cli: 'inspect --review-limit' },
    commentId: { cli: 'inspect --comment' },
    revisionId: { cli: 'inspect --revision' },
  },
  search_content: {
    sessionId: SESSION,
    query: { cli: 'search <query>' },
    regex: { cli: 'search --regex' },
    scope: { cli: 'search --scope' },
    caseSensitive: { cli: 'search --case-sensitive' },
    section: { cli: 'search --section' },
    includeDeleted: { cli: 'search --include-deleted' },
    offset: { cli: 'search --offset' },
    limit: { cli: 'search --limit' },
  },
  execute_batch: {
    sessionId: SESSION,
    operations: { cli: 'batch <ops.json|->' },
    sequential: { cli: 'batch --sequential' },
    maxSteps: { cli: 'batch <ops.json|->' }, // the `maxSteps` field of the ops file
    dryRun: { cli: 'batch --dry-run' },
    allowedDir: { cli: 'batch --allowed-dir' },
    styleGuide: { cli: 'batch --style-guide' },
  },
  save_document: {
    sessionId: SESSION,
    outPath: { cli: 'batch --out' },
    message: { mcpOnly: 'The history message of a save. A command writes its own message (`batch: <n> operations`).' },
    author: { cli: 'batch --author' },
    allowMacros: { cli: 'batch --allow-macros' },
    stripMacros: { cli: 'batch --strip-macros' },
    strict: { cli: 'batch --strict' },
    copy: { cli: 'batch --out' }, // a command writes its result to --out and leaves the input file as it was
    overwrite: SESSION_STATE('`overwrite` replaces a file that changed while the session held it open; a command reads and writes in one go.'),
  },
  close_document: { sessionId: SESSION },
  new_document: {
    outPath: { cli: 'create <out.docx>' },
    template: { cli: 'create --template' },
    variables: { cli: 'create --var' },
    stripMacros: { cli: 'create --strip-macros' },
    page: { cli: 'create --page-size' },
    force: { cli: 'create --force' },
    styleGuide: { cli: 'create --style-guide' },
    author: { cli: 'batch --author' },
    sessionId: SESSION,
  },
  compose_document: {
    sessionId: SESSION,
    markdown: { cli: 'compose <file.md|->' },
    allowedDir: { cli: 'compose --allowed-dir' },
    styleGuide: { cli: 'compose --style-guide' },
    dollarMath: { cli: 'compose --dollar-math' },
    body: { cli: 'compose --replace-body' },
    anchor: { cli: 'compose --anchor' },
    position: { cli: 'compose --position' },
  },
  export_document: {
    sessionId: SESSION,
    format: { cli: 'export --format' },
    outPath: { cli: 'export --output' },
    imageMode: { cli: 'export --image-mode' },
    view: { cli: 'export --view' },
    assetPrefix: { cli: 'export --asset-prefix' },
    tagged_pdf: { cli: 'export --untagged' }, // PDF is tagged by default; the flag turns it off
    tagged: { cli: 'export --untagged' },
    strict: { cli: 'export --strict' },
    renderer: { cli: 'export --renderer' },
    allowNetworkReferences: { cli: 'export --allow-network-references' },
    showMarkup: { cli: 'export --show-markup' },
    requireVerifiedToc: { cli: 'export --require-verified-toc' },
  },
  visual_inspect: {
    sessionId: SESSION,
    pages: { cli: 'visual --page' }, // one page for each command; the MCP tool takes a list
    withVisual: { cli: 'inspect --visual' },
    format: { cli: 'visual --format' },
    jpegQuality: { cli: 'visual --jpeg-quality' },
    dpi: { cli: 'visual --dpi' },
    outputDir: { cli: 'visual --out' },
    renderer: { cli: 'visual --renderer' },
    pdfToImage: { cli: 'visual --pdf-to-image' },
    allowNetworkReferences: { cli: 'visual --allow-network-references' },
    showMarkup: { cli: 'visual --show-markup' },
  },
  export_original_document: {
    sessionId: SESSION,
    outPath: { cli: 'history --export-original' },
    overwrite: { cli: 'history --force' },
  },
  restore_original_document: {
    sessionId: SESSION,
    discard: SESSION_STATE('`discard` drops unsaved edits of the session.'),
  },
  get_document_history: {
    sessionId: SESSION,
    limit: { cli: 'history --limit' },
    offset: { cli: 'history --offset' },
  },
  preview_revert: {
    sessionId: SESSION,
    steps: { cli: 'preview-revert --steps' },
    commitOid: { mcpOnly: 'The CLI reverts by `--steps`; a commit id is for the MCP history list.' },
  },
  revert_document: {
    sessionId: SESSION,
    steps: { cli: 'revert --steps' },
    commitOid: { mcpOnly: 'The CLI reverts by `--steps`; a commit id is for the MCP history list.' },
    discardUnsaved: SESSION_STATE('`discardUnsaved` drops unsaved edits of the session.'),
    overwrite: SESSION_STATE('`overwrite` replaces a file that changed while the session held it open.'),
    message: { mcpOnly: 'The CLI writes its own history message.' },
    author: { cli: 'batch --author' },
    reason: { mcpOnly: 'The CLI writes its own history message.' },
  },
  redo_document: {
    sessionId: SESSION,
    overwrite: SESSION_STATE('`overwrite` replaces a file that changed while the session held it open.'),
    message: { mcpOnly: 'The CLI writes its own history message.' },
    author: { cli: 'batch --author' },
    reason: { mcpOnly: 'The CLI writes its own history message.' },
  },
  validate_document: { sessionId: SESSION },
  get_stats: { sessionId: SESSION },
  sanitize_document: {
    sessionId: SESSION,
    zeroRetention: { cli: 'sanitize --zero-retention' },
    purgeRSIDs: { cli: 'sanitize --client-safe' },
    purgeAuthors: { cli: 'sanitize --client-safe' },
    purgeExif: { cli: 'sanitize --client-safe' },
    purgePII: { cli: 'sanitize --redact-pii' },
    acceptAllRevisions: { cli: 'sanitize --accept-all-revisions' },
    stripComments: { cli: 'sanitize --strip-comments' },
    replacementAuthor: { cli: 'sanitize --replacement-author' },
    allowMacros: { cli: 'sanitize --allow-macros' },
    stripMacros: { cli: 'sanitize --strip-macros' },
  },
  normalize_document: { sessionId: SESSION },
  describe_operation: {
    action: { cli: 'batch --schema' },
  },
  import_document: {
    sessionId: SESSION,
    path: { cli: 'import <file.md>' },
    allowedDir: { cli: 'import --allowed-dir' },
    styleGuide: { cli: 'import --style-guide' },
    dollarMath: { cli: 'import --dollar-math' },
    body: { cli: 'compose --replace-body' },
  },
};

const optionsOf = (schema: unknown): string[] =>
  Object.keys(((z.toJSONSchema(schema as z.ZodType, { target: 'draft-7', io: 'input' }) as { properties?: Record<string, unknown> }).properties ?? {}));

describe('MCP tool options and CLI flags', () => {
  const tools = getToolDefinitions();

  it('every MCP tool and option has an entry in the parity table, and the table has no stale entry', () => {
    const live: Record<string, string[]> = {};
    for (const tool of tools) live[tool.name] = optionsOf(tool.schema).sort();
    const listed: Record<string, string[]> = {};
    for (const [name, options] of Object.entries(TABLE)) listed[name] = Object.keys(options).sort();
    const unlisted = Object.keys(live).filter((name) => !(name in TABLE));
    const stale = Object.keys(listed).filter((name) => !(name in live));
    expect({ unlisted, stale }).toEqual({ unlisted: [], stale: [] });
    for (const [name, options] of Object.entries(live)) {
      expect({ tool: name, missing: options.filter((o) => !listed[name].includes(o)), stale: listed[name].filter((o) => !options.includes(o)) }).toEqual({ tool: name, missing: [], stale: [] });
    }
  });

  it('every CLI flag and argument named in the table is in the usage text of its command', () => {
    const problems: string[] = [];
    for (const [tool, options] of Object.entries(TABLE)) {
      for (const [option, equivalent] of Object.entries(options)) {
        if ('mcpOnly' in equivalent) continue;
        const [command, name] = equivalent.cli.split(' ', 2) as [string, string | undefined];
        const help = commandHelpText(command);
        if (help === undefined) problems.push(`${tool}.${option}: no CLI command "${command}"`);
        else if (name !== undefined && !help.split('\n')[0].includes(name) && !help.includes(name)) problems.push(`${tool}.${option}: "${command}" does not list ${name}`);
      }
    }
    expect(problems).toEqual([]);
  });

  it('an option that is MCP-only says why', () => {
    for (const options of Object.values(TABLE)) for (const [option, equivalent] of Object.entries(options)) if ('mcpOnly' in equivalent) expect(equivalent.mcpOnly.length, option).toBeGreaterThan(15);
  });
});
