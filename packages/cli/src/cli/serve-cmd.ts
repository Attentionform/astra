/**
 * `astra mcp` and `astra --stdio-worker`: the two ways to run ASTra as a server from the one program.
 *
 * Both are served by `@attentionform/astra-mcp-server`. `mcp` is the MCP server on standard input and output, and `--stdio-worker` is the JSON-lines
 * worker (see `docs/worker-protocol.md`). The options after the name are those of the server.
 */
import * as path from 'path';
import { printStderr } from './output';
import { CLI_NAME, EXIT_FAIL } from './output';

/** True when the arguments ask for the MCP server or the worker, which take over standard input and output. */
export function isServeRequest(argv: readonly string[]): boolean {
  return argv[0] === 'mcp' || argv.includes('--stdio-worker');
}

export async function runServe(argv: readonly string[]): Promise<number> {
  let server: typeof import('@attentionform/astra-mcp-server/serve');
  try {
    server = await import('@attentionform/astra-mcp-server/serve');
  } catch (err) {
    printStderr(`${CLI_NAME}: the server module is not installed (${err instanceof Error ? err.message.split('\n')[0] : String(err)}). Remedy: install @attentionform/astra-mcp-server next to this program, or use the standalone build.`);
    return EXIT_FAIL;
  }
  if (argv[0] === 'mcp') return server.main(['node', 'astra-mcp-server', ...argv.slice(1)]);

  const args = argv.filter((a) => a !== '--stdio-worker');
  // The worker takes the same folder options as the MCP server; anything else is a mistake.
  const roots: string[] = [];
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--allowed-dir' && args[i + 1] && !args[i + 1].startsWith('-')) roots.push(path.resolve(args[++i]));
    else if (a.startsWith('--allowed-dir=') && a.length > '--allowed-dir='.length) roots.push(path.resolve(a.slice('--allowed-dir='.length)));
    else {
      printStderr(`${CLI_NAME}: --stdio-worker takes only --allowed-dir <dir> (repeatable). Remedy: remove '${a}'.`);
      return 2;
    }
  }
  if (roots.length > 0) {
    const current = (process.env.ASTRA_EXTRA_DOC_ROOTS || '').split(path.delimiter).filter(Boolean);
    process.env.ASTRA_EXTRA_DOC_ROOTS = [...new Set([...current, ...roots])].join(path.delimiter);
  }
  return server.runWorker({ input: process.stdin, output: process.stdout });
}
