import * as fs from 'fs';
import * as path from 'path';
import { getServedToolNames, SERVER_VERSION } from '../packages/mcp-server/src/index';
import { generateSchemasToDir, getToolDefinitions, publishedToolSchema } from '../packages/engine/src/tool-layer/lib/mcp/schema-dump';
import { EDIT_ACTIONS } from '../packages/engine/src/agent/toolkit';

function assertFullCoverage(): void {
  const served = [...getServedToolNames()].sort();
  const generated = getToolDefinitions().map((t) => t.name).sort();
  const missing = served.filter((n) => !generated.includes(n));
  const extra = generated.filter((n) => !served.includes(n));
  if (missing.length > 0 || extra.length > 0) {
    throw new Error(
      `[generate_mcp_schemas] tool coverage drift: missing [${missing.join(', ')}], extra [${extra.join(', ')}]. ` +
        'Generator must byte-cover every served tool.'
    );
  }
}

function resolveTarget(): string {
  const raw = process.argv[2];
  if (raw) return path.resolve(raw);
  return path.resolve(__dirname, '../schemas/mcp');
}

function run(): void {
  assertFullCoverage();
  const target = resolveTarget();
  const result = generateSchemasToDir(target, SERVER_VERSION);
  // The two tools whose schema names the actions that a model may use: the small profiles (edit) list only EDIT_ACTIONS. Python takes them from here, so that
  // both languages show a model the same schema.
  const tools: Record<string, unknown> = {};
  for (const tool of getToolDefinitions()) {
    if (tool.name === 'execute_batch' || tool.name === 'describe_operation') tools[tool.name] = publishedToolSchema(tool, EDIT_ACTIONS);
  }
  fs.writeFileSync(path.join(target, '_edit-profile.json'), `${JSON.stringify({ actions: [...EDIT_ACTIONS], tools }, null, 2)}\n`, 'utf8');
  process.stdout.write(`[generate_mcp_schemas] Generating schemas for ${result.count} tools into: ${target}\n`);
  process.stdout.write(`[generate_mcp_schemas] Successfully wrote ${result.count} schema files.\n`);
}

const entry = process.argv[1] ?? '';
if (entry.endsWith('generate_mcp_schemas.ts') || entry.endsWith('generate_mcp_schemas.js')) {
  run();
}

export { assertFullCoverage, resolveTarget, run };
