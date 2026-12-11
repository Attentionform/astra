import * as fs from 'fs';
import * as path from 'path';
import { z } from 'zod';
import {
  CloseDocumentSchema,
  ExecuteBatchSchema,
  GetDocumentHistorySchema,
  ExportOriginalDocumentSchema,
  RestoreOriginalDocumentSchema,
  GetStatsSchema,
  GIT_HISTORY_DESCRIPTIONS,
  ImportDocumentSchema,
  InspectDocumentSchema,
  LEAN6_DESCRIPTIONS,
  NormalizeDocumentSchema,
  OpenDocumentSchema,
  PARITY_DESCRIPTIONS,
  PreviewRevertSchema,
  RedoDocumentSchema,
  RevertDocumentSchema,
  SanitizeDocumentSchema,
  SaveDocumentSchema,
  SearchContentSchema,
  ValidateDocumentSchema,
} from '../mcp-tool-adapter';
import { EXPORT_DOCUMENT_DESCRIPTION, ExportDocumentSchema } from '../../tools/export';
import { VISUAL_INSPECT_DESCRIPTION, VisualInspectSchema } from '../../tools/visual';
import { COMPOSE_DOCUMENT_DESCRIPTION, ComposeDocumentSchema } from '../../tools/compose-document';
import { NEW_DOCUMENT_DESCRIPTION, NewDocumentSchema } from '../../tools/new-document';
import { DESCRIBE_OPERATION_DESCRIPTION, DescribeOperationSchema } from '../../tools/describe-operation';
import { operationActions, operationCheatSheet } from '../../../internal';

export const SCHEMA_STAMP_KEY = 'x-generated-from';

export interface ToolDefinition {
  name: string;
  description: string;
  schema: unknown;
}

export function getToolDefinitions(): ToolDefinition[] {
  return [
    { name: 'open_document', description: LEAN6_DESCRIPTIONS.open_document, schema: OpenDocumentSchema },
    { name: 'inspect_document', description: LEAN6_DESCRIPTIONS.inspect_document, schema: InspectDocumentSchema },
    { name: 'search_content', description: LEAN6_DESCRIPTIONS.search_content, schema: SearchContentSchema },
    { name: 'execute_batch', description: LEAN6_DESCRIPTIONS.execute_batch, schema: ExecuteBatchSchema },
    { name: 'save_document', description: LEAN6_DESCRIPTIONS.save_document, schema: SaveDocumentSchema },
    { name: 'close_document', description: LEAN6_DESCRIPTIONS.close_document, schema: CloseDocumentSchema },
    { name: 'new_document', description: NEW_DOCUMENT_DESCRIPTION, schema: NewDocumentSchema },
    { name: 'compose_document', description: COMPOSE_DOCUMENT_DESCRIPTION, schema: ComposeDocumentSchema },
    { name: 'export_document', description: EXPORT_DOCUMENT_DESCRIPTION, schema: ExportDocumentSchema },
    { name: 'visual_inspect', description: VISUAL_INSPECT_DESCRIPTION, schema: VisualInspectSchema },
    { name: 'export_original_document', description: GIT_HISTORY_DESCRIPTIONS.export_original_document, schema: ExportOriginalDocumentSchema },
    { name: 'restore_original_document', description: GIT_HISTORY_DESCRIPTIONS.restore_original_document, schema: RestoreOriginalDocumentSchema },
    { name: 'get_document_history', description: GIT_HISTORY_DESCRIPTIONS.get_document_history, schema: GetDocumentHistorySchema },
    { name: 'preview_revert', description: GIT_HISTORY_DESCRIPTIONS.preview_revert, schema: PreviewRevertSchema },
    { name: 'revert_document', description: GIT_HISTORY_DESCRIPTIONS.revert_document, schema: RevertDocumentSchema },
    { name: 'redo_document', description: GIT_HISTORY_DESCRIPTIONS.redo_document, schema: RedoDocumentSchema },
    { name: 'validate_document', description: PARITY_DESCRIPTIONS.validate_document, schema: ValidateDocumentSchema },
    { name: 'get_stats', description: PARITY_DESCRIPTIONS.get_stats, schema: GetStatsSchema },
    { name: 'sanitize_document', description: PARITY_DESCRIPTIONS.sanitize_document, schema: SanitizeDocumentSchema },
    { name: 'normalize_document', description: PARITY_DESCRIPTIONS.normalize_document, schema: NormalizeDocumentSchema },
    { name: 'import_document', description: PARITY_DESCRIPTIONS.import_document, schema: ImportDocumentSchema },
    { name: 'describe_operation', description: DESCRIBE_OPERATION_DESCRIPTION, schema: DescribeOperationSchema },
  ];
}

export function buildStamp(version: string): string {
  return `astra-mcp-server@${version}`;
}

/** The SDK defaults to inlining repeated Zod nodes. Use shared definitions for
 * the published catalog while keeping the same Zod schemas for call validation. */
export function compactToolSchema(schema: unknown): Record<string, unknown> {
  const raw = z.toJSONSchema(schema as z.ZodType, {target:'draft-7', io:'input', reused:'ref'}) as Record<string, unknown>;
  if (raw.definitions && Object.keys(raw.definitions as Record<string, unknown>).length === 0) delete raw.definitions;
  return raw;
}

/**
 * The input schema that a client sees for a tool. For `execute_batch` the list of operations is given in its short form: each item is an object with an
 * `action` (and, where the action has them, an `operation`), and the description names every action with its operations. The full fields of an action come
 * from `describe_operation`. Calls are still checked against the complete schema (`ExecuteBatchSchema`), so nothing is accepted that was not before.
 * With `only`, the tool lists just those actions (a toolkit of a small profile): `execute_batch` names them in the description and the enum, and `describe_operation` takes them.
 */
export function publishedToolSchema(tool: { name: string; schema: unknown }, only?: readonly string[]): Record<string, unknown> {
  const raw = compactToolSchema(tool.schema);
  if (tool.name === 'describe_operation' && only !== undefined) {
    const action = (raw.properties as Record<string, Record<string, unknown>>).action;
    if (action) action.enum = operationActions().filter((a) => only.includes(a));
  }
  if (tool.name !== 'execute_batch') return raw;
  const properties = raw.properties as Record<string, Record<string, unknown>>;
  // The other parameters may point at shared definitions, which are dropped below: put each one in place.
  const definitions = (raw.definitions ?? {}) as Record<string, Record<string, unknown>>;
  const inline = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(inline);
    if (value === null || typeof value !== 'object') return value;
    const node = value as Record<string, unknown>;
    const ref = typeof node.$ref === 'string' ? definitions[node.$ref.replace('#/definitions/', '')] : undefined;
    if (ref) return inline({ ...ref, ...Object.fromEntries(Object.entries(node).filter(([k]) => k !== '$ref')) });
    const all = node.allOf;
    if (Array.isArray(all) && all.length === 1 && typeof (all[0] as Record<string, unknown>)?.$ref === 'string') {
      const rest = Object.fromEntries(Object.entries(node).filter(([k]) => k !== 'allOf'));
      return inline({ ...definitions[String((all[0] as Record<string, unknown>).$ref).replace('#/definitions/', '')], ...rest });
    }
    return Object.fromEntries(Object.entries(node).map(([k, v]) => [k, inline(v)]));
  };
  for (const key of Object.keys(properties)) if (key !== 'operations') properties[key] = inline(properties[key]) as Record<string, unknown>;
  properties.operations = {
    type: 'array',
    minItems: 1,
    maxItems: 500,
    items: {
      type: 'object',
      description: `One operation. Fields depend on the action: call describe_operation({action}) for the exact fields, which are required, and examples. Actions: ${operationCheatSheet(only)}.`,
      properties: {
        action: { type: 'string', enum: operationActions().filter((a) => only === undefined || only.includes(a)) },
        operation: { type: 'string' },
        target: { type: 'string' },
        anchor: { type: 'string' },
        position: { type: 'string', enum: ['before', 'after'] },
        text: { type: 'string' },
      },
      required: ['action'],
      additionalProperties: true,
    },
  };
  delete raw.definitions;
  return raw;
}

export function generateSchemasToDir(
  targetDir: string,
  version: string
): { written: string[]; count: number } {
  if (!fs.existsSync(targetDir)) {
    fs.mkdirSync(targetDir, { recursive: true });
  }
  const stamp = buildStamp(version);
  const written: string[] = [];
  for (const tool of getToolDefinitions()) {
    const raw = publishedToolSchema(tool);
    const payload = {
      name: tool.name,
      description: tool.description,
      parameters: raw,
      [SCHEMA_STAMP_KEY]: stamp,
    };
    const filePath = path.join(targetDir, `${tool.name}.json`);
    fs.writeFileSync(filePath, JSON.stringify(payload, null, 2) + '\n', 'utf8');
    written.push(filePath);
  }
  return { written, count: written.length };
}

export interface SchemaMismatch {
  file: string;
  stamped: string;
  expected: string;
}

export function checkSchemasInDir(
  dir: string,
  expectedVersion: string
): { ok: boolean; mismatches: SchemaMismatch[]; checked: number } {
  const expected = buildStamp(expectedVersion);
  const mismatches: SchemaMismatch[] = [];
  let checked = 0;
  for (const tool of getToolDefinitions()) {
    const file = path.join(dir, `${tool.name}.json`);
    checked += 1;
    let stamped = '<missing>';
    try {
      const raw = JSON.parse(fs.readFileSync(file, 'utf8')) as Record<string, unknown>;
      const value = raw[SCHEMA_STAMP_KEY];
      stamped = typeof value === 'string' ? value : '<unstamped>';
    } catch {
      stamped = '<missing>';
    }
    if (stamped !== expected) {
      mismatches.push({ file, stamped, expected });
    }
  }
  return { ok: mismatches.length === 0, mismatches, checked };
}

export function formatMismatchWarning(mismatches: SchemaMismatch[]): string {
  const lines = mismatches.map((m) => `  ${path.basename(m.file)}: stamped ${m.stamped}, installed ${m.expected}`);
  return (
    'Schema cache is stale: regenerated wire schemas differ from the installed server. ' +
    'Refresh file-based client copies with `astra-mcp-server --dump-schemas <dir>` ' +
    'and restart memory-cached clients.\n' +
    lines.join('\n')
  );
}
