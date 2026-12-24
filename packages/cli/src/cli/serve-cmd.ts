/**
 * `astra mcp` and `astra --stdio-worker`: the two ways to run ASTra as a server from the one program.
 *
 * Both are served by `@attentionform/astra-mcp-server`. `mcp` is the MCP server on standard input and output, and `--stdio-worker` is the JSON-lines
 * worker (see `docs/worker-protocol.md`). The options after the name are those of the server.
 */
import * as fs from 'fs';
import * as path from 'path';
import { printStderr } from './output';
import { CLI_NAME, EXIT_FAIL, EXIT_USAGE } from './output';
import { expandHomePath } from '@attentionform/astra-engine/internal';
import { allowedDirError } from './named-files';

/** True when the arguments ask for the MCP server or the worker, which take over standard input and output. */
export function isServeRequest(argv: readonly string[]): boolean {
  // `mcp add`, `mcp remove` and `mcp list` are ordinary commands about the settings of an assistant; `mcp` with anything else is the server.
  if (argv[0] === 'mcp') return !['add', 'remove', 'list'].includes(argv[1] ?? '');
  return argv[0] === 'serve' || argv.includes('--stdio-worker');
}

export async function runServe(argv: readonly string[]): Promise<number> {
  let server: typeof import('@attentionform/astra-mcp-server/serve');
  try {
    server = await import('@attentionform/astra-mcp-server/serve');
  } catch (err) {
    printStderr(`${CLI_NAME}: the server module is not installed (${err instanceof Error ? err.message.split('\n')[0] : String(err)}). Remedy: install @attentionform/astra-mcp-server next to this program, or use the standalone build.`);
    return EXIT_FAIL;
  }
  if (argv[0] === 'mcp') {
    // A folder that is gone (deleted, or on a drive that is not mounted) must not take every tool away: the server starts, opens nothing
    // there, and says so. What is there and is no folder is a mistake in the command.
    const flags = argv.slice(1);
    const given = flags.flatMap((a, i) => (a === '--allowed-dir' && flags[i + 1] && !flags[i + 1].startsWith('-') ? [flags[i + 1]] : a.startsWith('--allowed-dir=') && a.length > '--allowed-dir='.length ? [a.slice('--allowed-dir='.length)] : []));
    const named = flags.includes('--help') || flags.includes('-h') ? [] : given.map(expandHomePath);
    const missing = named.filter((dir) => !fs.existsSync(dir));
    for (const dir of missing) printStderr(`${CLI_NAME}: warning: the folder "${dir}" is not there; nothing is opened in it until it is.`);
    const badFolder = allowedDirError('mcp', named.filter((dir) => !missing.includes(dir)));
    if (badFolder !== undefined) {
      printStderr(`${CLI_NAME}: usage error: ${badFolder}. Remedy: name a folder that exists.`);
      return EXIT_USAGE;
    }
    return server.main(['node', 'astra-mcp-server', ...flags]);
  }
  if (argv[0] === 'serve') return runHttpServe(server, argv.slice(1));

  const args = argv.filter((a) => a !== '--stdio-worker');
  // The worker takes the same folder options as the MCP server; anything else is a mistake.
  const roots: string[] = [];
  let showHostPaths = false;
  const limits: { maxDocuments?: number; maxMemoryBytes?: number } = {};
  const positive = (flag: string, raw: string | undefined): number | undefined => {
    const n = raw !== undefined && /^[0-9]+$/.test(raw) ? Number(raw) : NaN;
    if (Number.isSafeInteger(n) && n > 0) return n;
    printStderr(`${CLI_NAME}: ${flag} takes a whole number above 0. Remedy: pass ${flag} <n>.`);
    return undefined;
  };
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--show-paths') showHostPaths = true;
    else if (a === '--max-documents' || a === '--max-memory-mb') {
      const n = positive(a, args[++i]);
      if (n === undefined) return 2;
      if (a === '--max-documents') limits.maxDocuments = n;
      else limits.maxMemoryBytes = n * 1024 * 1024;
    }
    else if (a === '--allowed-dir' && args[i + 1] && !args[i + 1].startsWith('-')) roots.push(path.resolve(expandHomePath(args[++i])));
    else if (a.startsWith('--allowed-dir=') && a.length > '--allowed-dir='.length) roots.push(path.resolve(expandHomePath(a.slice('--allowed-dir='.length))));
    else {
      printStderr(`${CLI_NAME}: --stdio-worker takes only --allowed-dir <dir> (repeatable), --max-documents <n>, --max-memory-mb <n> and --show-paths. Remedy: remove '${a}'.`);
      return 2;
    }
  }
  const badRoot = allowedDirError('--stdio-worker', roots);
  if (badRoot !== undefined) {
    printStderr(`${CLI_NAME}: ${badRoot}. Remedy: name a folder that exists.`);
    return EXIT_USAGE;
  }
  if (roots.length > 0) {
    const current = (process.env.ASTRA_EXTRA_DOC_ROOTS || '').split(path.delimiter).filter(Boolean);
    process.env.ASTRA_EXTRA_DOC_ROOTS = [...new Set([...current, ...roots])].join(path.delimiter);
  }
  return server.runWorker({ input: process.stdin, output: process.stdout, ...limits, ...(showHostPaths ? { showHostPaths: true } : {}) });
}

const SERVE_USAGE = [
  `Usage: ${CLI_NAME} serve --http [--host <addr>] [--port <n>] [--token-file <file>] [--second-token-file <file>] [--work-dir <dir>] [--max-upload-mb <n>] [--max-sessions <n>] [--max-concurrent <n>] [--timeout-ms <n>] [--session-idle-ms <n>] [--cors-origin <origin>] [--allow-network-references]`,
  '',
  'Serve the MCP tools over HTTP for a web or mobile client. Documents are uploaded (POST /v1/documents), edited with the tools (POST /v1/tools/<tool>), and downloaded (GET /v1/documents/<sessionId>/file).',
  '  The token comes from --token-file, or from the environment variable ASTRA_SERVER_TOKEN (at least 24 characters, for example `(umask 077 && openssl rand -hex 32 > token)`). It is never taken from an option, so it stays out of process lists. A request without it gets 401.',
  '  --second-token-file <file> (or ASTRA_SERVER_SECOND_TOKEN)  a second token that is taken as well, to change the token with no request refused.',
  '  --host <addr>          address to listen on (default 127.0.0.1). Any other address needs a TLS proxy in front: the server speaks plain HTTP.',
  '  --port <n>             port (default: ASTRA_PORT, else 8787).  --work-dir <dir>  where the session folders go (default: a new private folder in the temporary folder).',
  '  --max-upload-mb <n> 25 · --max-xml-mb <n> 32 (what a document unpacks to; four times this for all open documents) · --max-sessions <n> 32 · --max-concurrent <n> 8 · --timeout-ms <n> 120000 · --session-idle-ms <n> 900000: the limits.',
  '  --cors-origin <origin> allow browsers on this one origin.  --allow-network-references  let a renderer load content from the network (off by default).',
  'Hosting ASTra for other people is a competing offering and needs its own licence (LICENSING.md).',
  'Exit 0 on a clean stop · 2 bad args.',
].join('\n');

async function runHttpServe(server: typeof import('@attentionform/astra-mcp-server/serve'), args: string[]): Promise<number> {
  if (args.includes('--help') || args.includes('-h')) {
    process.stdout.write(`${SERVE_USAGE}\n`);
    return 0;
  }
  const opts: Record<string, string> = {};
  let http = false;
  let allowNetwork = false;
  const valued = new Set(['--host', '--port', '--token-file', '--second-token-file', '--work-dir', '--max-upload-mb', '--max-xml-mb', '--max-sessions', '--max-concurrent', '--timeout-ms', '--session-idle-ms', '--cors-origin']);
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--http') http = true;
    else if (a === '--allow-network-references') allowNetwork = true;
    else if (valued.has(a) && args[i + 1] !== undefined) opts[a] = args[++i];
    else {
      printStderr(`${CLI_NAME}: serve: unknown or incomplete option "${a}". Remedy: run \`${CLI_NAME} serve --help\`.`);
      return 2;
    }
  }
  if (!http) {
    printStderr(`${CLI_NAME}: serve needs --http. Remedy: run \`${CLI_NAME} serve --http\` (see --help).`);
    return 2;
  }
  const wholeNumber = (name: string, allowZero = false): number | undefined => {
    if (opts[name] === undefined) return undefined;
    const raw = opts[name];
    if (!/^[0-9]+$/.test(raw)) throw new Error(`${name} must be a whole number`);
    const n = Number(raw);
    if (!Number.isSafeInteger(n) || (allowZero ? n < 0 : n <= 0)) {
      throw new Error(`${name} must be a whole number ${allowZero ? '0 or above' : 'above 0'}`);
    }
    return n;
  };
  // The port can also come from ASTRA_PORT, so a container's health check and its server read the same value.
  if (opts['--port'] === undefined && process.env.ASTRA_PORT) opts['--port'] = process.env.ASTRA_PORT;
  let token = (process.env.ASTRA_SERVER_TOKEN ?? '').trim();
  try {
    const port = wholeNumber('--port', true);
    if (port !== undefined && port > 65535) throw new Error('--port must be between 0 and 65535');
    const maxUploadMb = wholeNumber('--max-upload-mb');
    const maxXmlMb = wholeNumber('--max-xml-mb');
    const maxSessions = wholeNumber('--max-sessions');
    const maxConcurrent = wholeNumber('--max-concurrent');
    const timeoutMs = wholeNumber('--timeout-ms');
    const sessionIdleMs = wholeNumber('--session-idle-ms');
    const fromFile = (file: string): string => {
      if (!fs.existsSync(file)) throw new Error(`there is no token file "${file}". Remedy: make one (\`(umask 077 && openssl rand -hex 32 > token)\`) or name the right file`);
      // A warning only: a secret that a container or a cluster mounts is often readable by all inside it.
      if (process.platform !== 'win32' && (fs.statSync(file).mode & 0o077) !== 0) {
        printStderr(`${CLI_NAME}: serve: warning: other users of this computer can read the token file. Make it yours alone: chmod 600 "${file}"`);
      }
      return fs.readFileSync(file, 'utf8').trim();
    };
    if (opts['--token-file']) token = fromFile(opts['--token-file']);
    const second = opts['--second-token-file'] !== undefined ? fromFile(opts['--second-token-file']) : (process.env.ASTRA_SERVER_SECOND_TOKEN ?? '').trim();
    if (opts['--second-token-file'] !== undefined && second === '') {
      printStderr(`${CLI_NAME}: serve: the second token file "${opts['--second-token-file']}" is empty. Remedy: put the token in it, or leave the option out.`);
      return 2;
    }
    if (token.length < 24 || new Set(token).size < 4) {
      printStderr(`${CLI_NAME}: serve: a token of at least 24 characters (not blank or one repeated character) is required. Remedy: put one in a file (\`(umask 077 && openssl rand -hex 32 > token)\`) and pass --token-file, or set ASTRA_SERVER_TOKEN.`);
      return 2;
    }
    const running = await server.startHttpServer({
      token,
      ...(second ? { secondToken: second } : {}),
      ...(opts['--host'] ? { host: opts['--host'] } : {}),
      ...(port !== undefined ? { port } : {}),
      ...(opts['--work-dir'] ? { workDir: opts['--work-dir'] } : {}),
      ...(maxUploadMb !== undefined ? { maxUploadBytes: maxUploadMb * 1024 * 1024 } : {}),
      ...(maxXmlMb !== undefined ? { maxXmlBytes: maxXmlMb * 1024 * 1024 } : {}),
      ...(maxSessions !== undefined ? { maxSessions } : {}),
      ...(maxConcurrent !== undefined ? { maxConcurrent } : {}),
      ...(timeoutMs !== undefined ? { requestTimeoutMs: timeoutMs } : {}),
      ...(sessionIdleMs !== undefined ? { sessionIdleMs } : {}),
      ...(opts['--cors-origin'] ? { corsOrigin: opts['--cors-origin'] } : {}),
      ...(allowNetwork ? { allowNetworkReferences: true } : {}),
    });
    if (opts['--cors-origin']) {
      printStderr(`${CLI_NAME}: serve: warning: pages of ${opts['--cors-origin']} may call this server from a browser, and whoever opens such a page can read a token that is in it. The token is for your server, not for a page.`);
    }
    printStderr(`${CLI_NAME}: serving http://${running.host}:${running.port} (token required; plain HTTP, put TLS in front for any address but 127.0.0.1)`);
    await new Promise<void>((resolve) => {
      const stop = (): void => resolve();
      process.once('SIGINT', stop);
      process.once('SIGTERM', stop);
    });
    await running.close();
    return 0;
  } catch (err) {
    printStderr(`${CLI_NAME}: serve: ${err instanceof Error ? err.message.split('\n')[0] : String(err)}`);
    return 2;
  }
}
