#!/usr/bin/env node
/**
 * Entry of the `astra-mcp-server` program (`node dist/index.js`). All of the server is in `server.ts`, which has no side effects when imported;
 * `serve.ts` is the same library for a program that embeds the server, such as `astra mcp`.
 */
import { main, SERVER_NAME } from './server';

export * from './server';

// Auto-run ONLY when executed as the entrypoint (node dist/index.js / bin).
// Under vitest (or any import) process.argv[1] is the test runner, so helpers
// stay import-safe for smoke tests. Stdout is the MCP wire: log via stderr.
function isDirectEntry(): boolean {
  // The built file is CommonJS: when node runs it as the main script, require.main is this module.
  try {
    if (typeof require !== 'undefined' && typeof module !== 'undefined' && require.main === module) return true;
  } catch {
    /* not CommonJS: use the path checks */
  }
  const entry = process.argv?.[1] ?? '';
  return (
    entry.endsWith('/index.js') ||
    entry.endsWith('\\index.js') ||
    entry.endsWith('/index.ts') ||
    entry.endsWith('astra-mcp-server')
  );
}

if (isDirectEntry()) {
  main().then((code: number) => {
    process.exitCode = code;
  }).catch((err: unknown) => {
    const msg = err instanceof Error ? err.message : String(err);
    console.error(`[${SERVER_NAME}] fatal: ${msg}`);
    process.exitCode = 1;
  });
}
export { createMcpAgentToolkit, McpAgentToolkit, MCP_EDIT_ACTIONS } from './toolkit';
export type { McpAgentToolkitOptions, McpToolDefinition, McpToolOutcome, McpToolProfile } from './toolkit';
