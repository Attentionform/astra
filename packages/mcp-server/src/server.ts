#!/usr/bin/env node
/**
 * @attentionform/astra-mcp-server — Track-B lean-6 MCP server over stdio.
 *
 * Exposes 22 tools (lean-6 + new_document + compose_document + export + visual + operation reference + git history + document audit):
 *   open_document / inspect_document / search_content /
 *   execute_batch / save_document / close_document / new_document /
 *   compose_document /
 *   export_document / visual_inspect / describe_operation /
 *   get_document_history / preview_revert / revert_document / redo_document /
 *   export_original_document / restore_original_document /
 *   validate_document / get_stats / sanitize_document / normalize_document / import_document
 *
 * Engine wiring:
 *   the session store + lean-6 handlers live in the local lib
 *   (`./lib/session-store.ts`, `./lib/mcp-tool-adapter.ts`).
 *   Tool names, input shapes and the {ok:false,code,message,remedy} error contract
 *   stay identical across refactors (clients pin them).
 *
 * Transport notes:
 *   - stdio only (stdout is the JSON-RPC wire — NEVER log to stdout).
 *   - every handler result is serialized as a single text content frame;
 *     {ok:false,...} results are additionally flagged isError:true
 *     (fail-closed: the model must fix-and-retry per `remedy`, never assume
 *     the mutation landed).
 */

import { serverUpdateCheck } from './update-check';
import * as path from 'path';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { whenInputEnds } from './input-end';
import { ListToolsRequestSchema } from '@modelcontextprotocol/sdk/types.js';

// ── Engine wiring: local lib imports ─────────
import { isOfficeVersion, type OfficeVersion } from '@attentionform/astra-engine/internal';
import { closeNativeValidator, expandHomePath, officeVersionChoices, setDuplicateParaIdPolicy } from '@attentionform/astra-engine/internal';
import { shownResult } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/errors';
import { configureOfficeVersion, serverOfficeVersion } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/validation-target';
import { setOpenValidationTimeoutMs, setStrictValidationDefault, strictValidationDefault } from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/baseline-gate';
import {
  createMcpSessionStore,
  getMcpAllowedRoots,
  hasClientSessionIdHatch,
  type McpSessionStore,
} from '@attentionform/astra-engine/internal/tool-layer/lib/session-store';
import {
  CloseDocumentSchema,
  ExecuteBatchSchema,
  GetDocumentHistorySchema,
  ExportOriginalDocumentSchema,
  RestoreOriginalDocumentSchema,
  GetStatsSchema,
  GIT_HISTORY_DESCRIPTIONS,
  GIT_HISTORY_HANDLERS,
  GIT_HISTORY_TOOL_NAMES,
  ImportDocumentSchema,
  InspectDocumentSchema,
  LEAN6_DESCRIPTIONS,
  LEAN6_HANDLERS,
  LEAN6_TOOL_NAMES,
  NormalizeDocumentSchema,
  OpenDocumentSchema,
  PARITY_DESCRIPTIONS,
  PARITY_TOOL_NAMES,
  PreviewRevertSchema,
  RedoDocumentSchema,
  RevertDocumentSchema,
  SanitizeDocumentSchema,
  SaveDocumentSchema,
  SearchContentSchema,
  ValidateDocumentSchema,
  type GitHistoryToolName,
  type Lean6ToolName,
  type ParityToolName,
} from '@attentionform/astra-engine/internal/tool-layer/lib/mcp-tool-adapter';
import { ExportDocumentSchema, EXPORT_DOCUMENT_DESCRIPTION, handleExportDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/export';
import { VisualInspectSchema, VISUAL_INSPECT_DESCRIPTION, handleVisualInspect } from '@attentionform/astra-engine/internal/tool-layer/tools/visual';
import { NewDocumentSchema, NEW_DOCUMENT_DESCRIPTION, handleNewDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/new-document';
import { DescribeOperationSchema, DESCRIBE_OPERATION_DESCRIPTION, handleDescribeOperation } from '@attentionform/astra-engine/internal/tool-layer/tools/describe-operation';
import { ComposeDocumentSchema, COMPOSE_DOCUMENT_DESCRIPTION, handleComposeDocument } from '@attentionform/astra-engine/internal/tool-layer/tools/compose-document';
import {
  handleGetStats,
  handleImportDocument,
  handleNormalizeDocument,
  handleSanitizeDocument,
  handleValidateDocument,
} from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/handlers/parity';
import {
  checkSchemasInDir,
  formatMismatchWarning,
  generateSchemasToDir,
  getToolDefinitions,
  publishedToolSchema,
} from '@attentionform/astra-engine/internal/tool-layer/lib/mcp/schema-dump';
import packageJson from '../package.json';

export const SERVER_NAME = 'astra-mcp-server';
export const SERVER_VERSION: string = (packageJson as { version?: string }).version ?? '0.1.0';

/** The JSON-lines worker, started by `astra --stdio-worker`. */
export { runWorker, workerToolNames, WORKER_PROTOCOL_VERSION, WORKER_DEFAULT_LIMITS } from './worker';
export type { WorkerOptions } from './worker';

/** Re-exported so smoke tests can pin the locked tool set without transport. */
export { LEAN6_TOOL_NAMES, GIT_HISTORY_TOOL_NAMES, PARITY_TOOL_NAMES };
export { createMcpSessionStore, type McpSessionStore };
export type { Lean6ToolName, GitHistoryToolName, ParityToolName };

type TextResult = {
  content: { type: 'text'; text: string }[];
  isError?: boolean;
};

/** A line for the assistant that goes with the next reply, once: a newer version exists. */
let pendingNotice: string | undefined;

export function setUpdateNotice(line: string | undefined): void {
  pendingNotice = line;
}

/**
 * Loading what a document names on the network is for the person who runs the server to allow, not for the assistant: text in a document
 * can ask an assistant for it.
 */
function networkRefusal(args: unknown): Record<string, unknown> | undefined {
  if ((args as { allowNetworkReferences?: unknown } | null)?.allowNetworkReferences !== true) return undefined;
  if (/^(?:1|true|yes|on)$/i.test((process.env.ASTRA_ALLOW_NETWORK_REFERENCES ?? '').trim())) return undefined;
  return {
    ok: false,
    code: 'E_SANDBOX',
    message: 'This server does not load what a document names on the network.',
    remedy: 'Call again without allowNetworkReferences. The person who set up ASTra can allow it with ASTRA_ALLOW_NETWORK_REFERENCES=1 in the server settings.',
  };
}

function toTextResult(raw: unknown): TextResult {
  const result = shownResult(raw);
  const failed =
    typeof result === 'object' &&
    result !== null &&
    (result as { ok?: unknown }).ok === false;
  const content: TextResult['content'] = [{ type: 'text', text: JSON.stringify(result) }];
  if (pendingNotice !== undefined) {
    content.push({ type: 'text', text: pendingNotice });
    pendingNotice = undefined;
  }
  return { content, ...(failed ? { isError: true as const } : {}) };
}

/**
 * Ordered tool names served on stdio (lean-6 + new_document + compose_document +
 * export + visual + git history + document audit). Single list so --help and the serving line agree.
 */
export function getServedToolNames(): string[] {
  return [
    ...LEAN6_TOOL_NAMES,
    'new_document',
    'compose_document',
    'export_document',
    'visual_inspect',
    ...GIT_HISTORY_TOOL_NAMES,
    ...PARITY_TOOL_NAMES,
  ];
}

/** Usage text for --help and unknown-flag errors. Built from live constants. */
export function buildUsageText(): string {
  const tools = getServedToolNames();
  return [
    `${SERVER_NAME} v${SERVER_VERSION} — document IDE server over MCP stdio`,
    '',
    `Usage: ${SERVER_NAME} [options]`,
    '',
    'Options:',
    '  -h, --help              Print this usage and exit (server never starts)',
    '  -V, --version           Print the server version and exit (server never starts)',
    '  --allowed-dir <dir>     Permit document access under <dir> (repeatable;',
    '                          dash-leading values rejected); also via',
    '                          ASTRA_EXTRA_DOC_ROOTS',
    '  --allow-client-session-ids',
    '                          Permit client-supplied open_document/new_document',
    '                          sessionId (deterministic ids for tests; default:',
    '                          rejected with E_VALIDATION)',
    '  --strict-validation     A save refuses every validator error, including errors the file',
    '                          already had when opened (also ASTRA_STRICT_VALIDATION=1)',
    '  --open-validation-timeout <ms>',
    '                          How long open_document waits for the validator (default 5000;',
    '                          0 skips; also ASTRA_OPEN_VALIDATION_TIMEOUT_MS)',
    '  --office-version <version>',
    '                          Office schema version every check runs against, one of',
    `                          ${officeVersionChoices()}`,
    '                          (default Office2019; also ASTRA_OFFICE_VERSION). Fixed for the whole run.',
    '  --dump-schemas <dir>    Write one JSON schema per served tool into <dir>',
    '                          (each stamped with the server version); refreshes',
    '                          file-based client copies; server never starts',
    '  --check-schemas <dir>   Warn when stamped copies in <dir> differ from the',
    '                          installed server; exit 1 on mismatch, 0 when fresh',
    '  --                      End of options (no positionals: any use exits 2)',
    '',
    `Tools served — ${tools.length} tools: ${tools.join(', ')}`,
    '',
    'Transport: stdio only. Stdout is the JSON-RPC wire — logs go to stderr.',
    '',
    'Examples:',
    `  ${SERVER_NAME} --allowed-dir /home/user/docs`,
    `  ${SERVER_NAME} --help`,
    `  ${SERVER_NAME} --version`,
  ].join('\n');
}

/** Exit code for unknown flags / missing option values (usage goes to stderr). */
export const CLI_USAGE_ERROR = 2;

/**
 * Parse CLI arguments and environment variables for allowed directories (--allowed-dir / ASTRA_EXTRA_DOC_ROOTS).
 * Appends valid directories to ASTRA_EXTRA_DOC_ROOTS so the sandbox session store and export tools permit access.
 * Dash-leading --allowed-dir values are rejected (never added); parsing stops
 * at the first `--` end-of-options marker so flags after it stay positional.
 */
export function initAllowedDirs(argv: string[] = process.argv): void {
  const currentRoots = new Set(
    (process.env.ASTRA_EXTRA_DOC_ROOTS || '')
      .split(path.delimiter)
      .map((p) => p.trim())
      .filter(Boolean)
  );

  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--') break;
    if (argv[i] === '--allowed-dir' && argv[i + 1] && !argv[i + 1].startsWith('-')) {
      currentRoots.add(path.resolve(expandHomePath(argv[i + 1])));
      i++;
    } else if (argv[i].startsWith('--allowed-dir=')) {
      const value = argv[i].slice('--allowed-dir='.length).trim();
      if (value && !value.startsWith('-')) currentRoots.add(path.resolve(expandHomePath(value)));
    }
  }
  if (currentRoots.size > 0) {
    process.env.ASTRA_EXTRA_DOC_ROOTS = Array.from(currentRoots).join(path.delimiter);
  }
}

/**
 * Read a `--flag <dir>` / `--flag=<dir>` value from argv (first win).
 * Returns undefined when the flag is absent. Validation (missing or
 * dash-leading value) happens in main() before this runs.
 */
export function takeDirFlag(argv: readonly string[], flag: string): string | undefined {
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === flag && typeof argv[i + 1] === 'string') return argv[i + 1];
    if (argv[i].startsWith(`${flag}=`)) return argv[i].slice(flag.length + 1);
  }
  return undefined;
}

/**
 * Builds the MCP server bound to `store` (22 tools: lean-6 + new_document + compose_document + export + visual + git history + document audit).
 * A fresh store is created per call when omitted (no module-level singleton —
 * matches the backend session-store ownership rule).
 */
export function createAstraMcpServer(store: McpSessionStore = createMcpSessionStore()): McpServer {
  initAllowedDirs();
  const server = new McpServer({ name: SERVER_NAME, version: SERVER_VERSION });

  // McpServer.registerTool validates inputSchema (zod) at the SDK layer
  // BEFORE handlers run, so schema violations surface as MCP -32602 text
  // (isError:true, no {ok,remedy}) rather than the handler {ok:false,remedy}
  // envelope. Strict gates stay: no schema widening.
  server.registerTool(
    'open_document',
    { description: LEAN6_DESCRIPTIONS.open_document, inputSchema: OpenDocumentSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.open_document(store, args))
  );
  server.registerTool(
    'inspect_document',
    { description: LEAN6_DESCRIPTIONS.inspect_document, inputSchema: InspectDocumentSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.inspect_document(store, args))
  );
  server.registerTool(
    'search_content',
    { description: LEAN6_DESCRIPTIONS.search_content, inputSchema: SearchContentSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.search_content(store, args))
  );
  server.registerTool(
    'execute_batch',
    { description: LEAN6_DESCRIPTIONS.execute_batch, inputSchema: ExecuteBatchSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.execute_batch(store, args))
  );
  server.registerTool(
    'save_document',
    { description: LEAN6_DESCRIPTIONS.save_document, inputSchema: SaveDocumentSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.save_document(store, args))
  );
  server.registerTool(
    'close_document',
    { description: LEAN6_DESCRIPTIONS.close_document, inputSchema: CloseDocumentSchema },
    async (args: unknown) => toTextResult(await LEAN6_HANDLERS.close_document(store, args))
  );
  server.registerTool(
    'new_document',
    { description: NEW_DOCUMENT_DESCRIPTION, inputSchema: NewDocumentSchema },
    async (args: unknown) => toTextResult(await handleNewDocument(store, args))
  );
  server.registerTool(
    'compose_document',
    { description: COMPOSE_DOCUMENT_DESCRIPTION, inputSchema: ComposeDocumentSchema },
    async (args: unknown) => toTextResult(await handleComposeDocument(store, args))
  );
  server.registerTool(
    'export_document',
    { description: EXPORT_DOCUMENT_DESCRIPTION, inputSchema: ExportDocumentSchema },
    async (args: unknown) => toTextResult(networkRefusal(args) ?? (await handleExportDocument(store, args)))
  );
  server.registerTool(
    'visual_inspect',
    {
      description: VISUAL_INSPECT_DESCRIPTION,
      inputSchema: VisualInspectSchema,
    },
    async (args: unknown) => toTextResult(networkRefusal(args) ?? (await handleVisualInspect(store, args)))
  );
  server.registerTool(
    'export_original_document',
    { description: GIT_HISTORY_DESCRIPTIONS.export_original_document, inputSchema: ExportOriginalDocumentSchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.export_original_document(store, args))
  );
  server.registerTool(
    'restore_original_document',
    { description: GIT_HISTORY_DESCRIPTIONS.restore_original_document, inputSchema: RestoreOriginalDocumentSchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.restore_original_document(store, args))
  );
  server.registerTool(
    'get_document_history',
    { description: GIT_HISTORY_DESCRIPTIONS.get_document_history, inputSchema: GetDocumentHistorySchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.get_document_history(store, args))
  );
  server.registerTool(
    'preview_revert',
    { description: GIT_HISTORY_DESCRIPTIONS.preview_revert, inputSchema: PreviewRevertSchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.preview_revert(store, args))
  );
  server.registerTool(
    'revert_document',
    { description: GIT_HISTORY_DESCRIPTIONS.revert_document, inputSchema: RevertDocumentSchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.revert_document(store, args))
  );
  server.registerTool(
    'redo_document',
    { description: GIT_HISTORY_DESCRIPTIONS.redo_document, inputSchema: RedoDocumentSchema },
    async (args: unknown) => toTextResult(await GIT_HISTORY_HANDLERS.redo_document(store, args))
  );
  server.registerTool(
    'validate_document',
    { description: PARITY_DESCRIPTIONS.validate_document, inputSchema: ValidateDocumentSchema },
    async (args: unknown) => toTextResult(await handleValidateDocument(store, args))
  );
  server.registerTool(
    'get_stats',
    { description: PARITY_DESCRIPTIONS.get_stats, inputSchema: GetStatsSchema },
    async (args: unknown) => toTextResult(await handleGetStats(store, args))
  );
  server.registerTool(
    'sanitize_document',
    { description: PARITY_DESCRIPTIONS.sanitize_document, inputSchema: SanitizeDocumentSchema },
    async (args: unknown) => toTextResult(await handleSanitizeDocument(store, args))
  );
  server.registerTool(
    'normalize_document',
    { description: PARITY_DESCRIPTIONS.normalize_document, inputSchema: NormalizeDocumentSchema },
    async (args: unknown) => toTextResult(await handleNormalizeDocument(store, args))
  );
  server.registerTool(
    'import_document',
    { description: PARITY_DESCRIPTIONS.import_document, inputSchema: ImportDocumentSchema },
    async (args: unknown) => toTextResult(await handleImportDocument(store, args))
  );

  server.registerTool(
    'describe_operation',
    { description: DESCRIBE_OPERATION_DESCRIPTION, inputSchema: DescribeOperationSchema },
    async (args: unknown) => toTextResult(await handleDescribeOperation(store, args))
  );

  // Preserve the SDK's strict Zod call validation while sending the same
  // schemas with shared definitions to clients and to --dump-schemas.
  server.server.setRequestHandler(ListToolsRequestSchema, () => ({
    tools:getToolDefinitions().map(tool => ({
      name:tool.name, description:tool.description,
      inputSchema:publishedToolSchema(tool) as {type:'object'; [key:string]:unknown},
    })),
  }));

  return server;
}

/** stdio entrypoint: handle --help/--version/unknown flags, else connect and serve until the transport closes. */
export async function main(argv: string[] = process.argv): Promise<number> {
  const args = argv.slice(2);
  if (args.includes('--')) {
    // No positionals defined: `--` alone or with trailing args is a usage
    // error (flags after `--` are positional, never options).
    process.stderr.write(buildUsageText() + '\n');
    return CLI_USAGE_ERROR;
  }
  if (args.includes('--help') || args.includes('-h')) {
    process.stdout.write(buildUsageText() + '\n');
    return 0;
  }
  if (args.includes('--version') || args.includes('-V')) {
    process.stdout.write(`${SERVER_VERSION}\n`);
    return 0;
  }
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (arg === '--allow-client-session-ids' || arg === '--strict-validation') continue;
    if (arg === '--office-version' || arg.startsWith('--office-version=')) {
      const value = arg.includes('=') ? arg.slice(arg.indexOf('=') + 1) : args[i + 1];
      if (value === undefined || !isOfficeVersion(value)) {
        process.stderr.write(
          `Invalid --office-version ${JSON.stringify(value ?? '')}. Expected one of: ${officeVersionChoices()}\n` + buildUsageText() + '\n',
        );
        return CLI_USAGE_ERROR;
      }
      if (!arg.includes('=')) i++;
      continue;
    }
    if (arg === '--open-validation-timeout' || arg.startsWith('--open-validation-timeout=')) {
      const value = arg.includes('=') ? arg.slice(arg.indexOf('=') + 1) : args[i + 1];
      if (value === undefined || !/^\d+$/.test(value)) {
        process.stderr.write(buildUsageText() + '\n');
        return CLI_USAGE_ERROR;
      }
      if (!arg.includes('=')) i++;
      continue;
    }
    if (arg === '--dump-schemas' || arg === '--check-schemas') {
      const value = args[i + 1];
      if (!value || value.startsWith('-')) {
        process.stderr.write(buildUsageText() + '\n');
        return CLI_USAGE_ERROR;
      }
      i++;
      continue;
    }
    if (arg.startsWith('--dump-schemas=') || arg.startsWith('--check-schemas=')) {
      const value = arg.slice(arg.indexOf('=') + 1).trim();
      if (!value || value.startsWith('-')) {
        process.stderr.write(buildUsageText() + '\n');
        return CLI_USAGE_ERROR;
      }
      continue;
    }
    if (arg === '--allowed-dir') {
      const value = args[i + 1];
      if (!value || value.startsWith('-')) {
        process.stderr.write(buildUsageText() + '\n');
        return CLI_USAGE_ERROR;
      }
      i++;
      continue;
    }
    if (arg.startsWith('--allowed-dir=')) {
      const value = arg.slice('--allowed-dir='.length).trim();
      if (!value || value.startsWith('-')) {
        process.stderr.write(buildUsageText() + '\n');
        return CLI_USAGE_ERROR;
      }
      continue;
    }
    if (arg.startsWith('-')) {
      process.stderr.write(buildUsageText() + '\n');
      return CLI_USAGE_ERROR;
    }
  }
  initAllowedDirs(argv);
  if (args.includes('--strict-validation')) setStrictValidationDefault(true);
  // A save repairs paragraphs that share a w14:paraId and logs each one; strict validation keeps the refusal.
  setDuplicateParaIdPolicy(strictValidationDefault() ? 'refuse' : 'renumber');
  // The Office version is read once here and then fixed for the whole run: the flag, then ASTRA_OFFICE_VERSION.
  const officeFlag = takeDirFlag(argv, '--office-version');
  configureOfficeVersion(officeFlag as OfficeVersion | undefined);
  try {
    serverOfficeVersion();
  } catch (err) {
    process.stderr.write(`${(err as Error).message}\n` + buildUsageText() + '\n');
    return CLI_USAGE_ERROR;
  }
  const openTimeout = takeDirFlag(argv, '--open-validation-timeout');
  if (openTimeout !== undefined) setOpenValidationTimeoutMs(Number(openTimeout));
  const dumpDir = takeDirFlag(argv, '--dump-schemas');
  if (dumpDir !== undefined) {
    const resolved = path.resolve(dumpDir);
    const result = generateSchemasToDir(resolved, SERVER_VERSION);
    process.stdout.write(`[${SERVER_NAME} v${SERVER_VERSION}] wrote ${result.count} schemas to ${resolved}\n`);
    return 0;
  }
  const checkDir = takeDirFlag(argv, '--check-schemas');
  if (checkDir !== undefined) {
    const resolved = path.resolve(checkDir);
    const verdict = checkSchemasInDir(resolved, SERVER_VERSION);
    if (verdict.ok) {
      process.stdout.write(`[${SERVER_NAME} v${SERVER_VERSION}] schemas fresh (${verdict.checked} tools)\n`);
      return 0;
    }
    process.stderr.write(formatMismatchWarning(verdict.mismatches) + '\n');
    return 1;
  }
  const server = createAstraMcpServer(
    createMcpSessionStore({ allowClientSessionIds: hasClientSessionIdHatch(argv) || undefined })
  );
  const transport = new StdioServerTransport();
  await server.connect(transport);
  whenInputEnds(transport, process.stdin, () => {
    // The single-file build would wait for the validator process for ever.
    void closeNativeValidator().catch(() => {});
    // A request that was called off still runs and may start the validator again: the program ends all the same.
    setTimeout(() => process.exit(), 5_000).unref();
  });
  console.error(`[${SERVER_NAME} v${SERVER_VERSION}] serving ${getServedToolNames().length} tools on stdio; validating against ${serverOfficeVersion()}; allowed roots: ${getMcpAllowedRoots().join(', ')}`);
  void serverUpdateCheck(SERVER_VERSION, (line) => {
    setUpdateNotice(line);
    console.error(`[${SERVER_NAME}] ${line}`);
  }).catch(() => {
    /* a check never stops the server */
  });
  return 0;
}
