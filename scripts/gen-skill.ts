/**
 * Builds the two generated parts of the ASTra skill (rows 59 to 61):
 *
 *  1. `skill/astra/references/operations/<action>.md` and `operations.md`: the reference of every batch operation, made from `OperationSchema`
 *     (the schema that checks the operations) and from the examples of `operationExamples`, so it cannot differ from what the gate accepts.
 *  2. `packages/cli/src/cli/skill-bundle.generated.ts`: every file of `skill/astra/` as text, so `astra skill install` works from the npm package and
 *     from the standalone binary without reading a folder.
 *
 * `npm run gen:skill` writes both. `tests/unit/skill.test.ts` runs `buildSkillFiles()` and fails when a committed file differs.
 */
import * as fs from 'fs';
import * as path from 'path';
import { describeOperation, operationActions, operationJsonSchema, operationExamples } from '../packages/engine/src/internal';

export const REPO_ROOT = path.resolve(__dirname, '..');
export const SKILL_DIR = path.join(REPO_ROOT, 'skill', 'astra');
export const BUNDLE_FILE = path.join(REPO_ROOT, 'packages', 'cli', 'src', 'cli', 'skill-bundle.generated.ts');

type Schema = Record<string, unknown>;
const MAX_SAFE = 9007199254740991;

function resolveRef(schema: Schema, defs: Record<string, Schema>): Schema {
  let current = schema;
  for (let i = 0; i < 8; i++) {
    const ref = current.$ref;
    if (typeof ref === 'string' && ref.startsWith('#/definitions/')) {
      current = { ...(defs[ref.slice('#/definitions/'.length)] ?? {}), ...(typeof current.description === 'string' ? { description: current.description } : {}) };
      continue;
    }
    const all = current.allOf;
    if (Array.isArray(all) && all.length === 1) {
      const inner = resolveRef(all[0] as Schema, defs);
      current = { ...inner, ...(typeof current.description === 'string' ? { description: current.description } : {}) };
      continue;
    }
    break;
  }
  return current;
}

function range(min: unknown, max: unknown, unit: string): string {
  const lo = typeof min === 'number' ? min : undefined;
  const hi = typeof max === 'number' && max < MAX_SAFE ? max : undefined;
  if (lo !== undefined && hi !== undefined) return ` (${lo} to ${hi}${unit})`;
  if (hi !== undefined) return ` (up to ${hi}${unit})`;
  if (lo !== undefined && lo > 0) return ` (at least ${lo}${unit})`;
  return '';
}

/** A short, exact description of the type of a field. */
function typeOf(raw: Schema, defs: Record<string, Schema>, inArray = false): string {
  const s = resolveRef(raw, defs);
  if (Array.isArray(s.enum)) {
    const values = (s.enum as unknown[]).map((v) => JSON.stringify(v));
    return values.length > 30 ? `${values.slice(0, 30).join(' \\| ')} \\| ... (${values.length} values)` : values.join(' \\| ');
  }
  if ('const' in s) return JSON.stringify(s.const);
  for (const key of ['anyOf', 'oneOf'] as const) {
    const options = s[key];
    if (Array.isArray(options)) return [...new Set((options as Schema[]).map((o) => typeOf(o, defs, inArray)))].join(' or ');
  }
  switch (s.type) {
    case 'string':
      // Inside a list the length of one text is noise that hides the shape.
      return inArray ? 'string' : `string${range(s.minLength, s.maxLength, ' characters')}`;
    case 'integer':
      return `integer${range(typeof s.exclusiveMinimum === 'number' ? s.exclusiveMinimum + 1 : s.minimum, s.maximum, '')}`;
    case 'number':
      return `number${range(s.minimum, s.maximum, '')}`;
    case 'boolean':
      return 'boolean';
    case 'array': {
      const items = s.items ? typeOf(s.items as Schema, defs, true) : 'any';
      return `array of ${items.includes(' or ') ? `(${items})` : items}${inArray ? '' : range(s.minItems, s.maxItems, ' items')}`;
    }
    case 'object':
      return s.properties ? `object { ${Object.keys(s.properties as object).join(', ')} }` : 'object';
    default:
      return 'any';
  }
}

function describe(raw: Schema, defs: Record<string, Schema>): string {
  const s = resolveRef(raw, defs);
  return typeof s.description === 'string' ? s.description : '';
}

/** The Markdown reference of one action. */
function renderAction(action: string): string {
  const schema = operationJsonSchema(action) as Schema;
  const defs = (schema.definitions ?? {}) as Record<string, Schema>;
  const properties = (schema.properties ?? {}) as Record<string, Schema>;
  const required = new Set((schema.required ?? []) as string[]);
  const lines: string[] = [`# Operation \`${action}\``, '', `Generated from \`OperationSchema\`. Do not edit. Run \`npm run gen:skill\`.`, ''];
  const operation = properties.operation ? resolveRef(properties.operation, defs) : undefined;
  if (operation && Array.isArray(operation.enum)) lines.push(`Needs \`operation\`, one of: ${(operation.enum as string[]).map((v) => `\`${v}\``).join(', ')}.`, '');
  lines.push('| Field | Type | Required | Note |', '|---|---|---|---|');
  const long: Array<[string, string]> = [];
  for (const [name, prop] of Object.entries(properties)) {
    const note = describe(prop, defs).replace(/\|/g, '\\|').replace(/\n/g, ' ');
    const inline = note.length > 160 ? '(see below)' : note;
    if (note.length > 160) long.push([name, note]);
    lines.push(`| \`${name}\` | ${typeOf(prop, defs)} | ${required.has(name) ? 'yes' : 'no'} | ${inline} |`);
  }
  for (const [name, note] of long) lines.push('', `**\`${name}\`**: ${note}`);
  const notes = (describeOperation(action) as { notes?: readonly string[] }).notes;
  if (notes) lines.push('', '## Notes', '', ...notes.map((note) => `- ${note}`));
  const examples = Object.entries(operationExamples()).filter(([key]) => key === action || key.startsWith(`${action}_`));
  if (examples.length > 0) {
    lines.push('', '## Examples', '', 'Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.', '');
    for (const [key, example] of examples) lines.push(`${key}:`, '', '```json', JSON.stringify(example), '```', '');
  }
  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trimEnd() + '\n';
}

function renderIndex(actions: string[]): string {
  const lines = ['# Batch operations', '', 'Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.', '', 'One file for each `action`. Read only the one you need.', '', '| Action | Operations | File |', '|---|---|---|'];
  for (const action of actions) {
    const schema = operationJsonSchema(action) as Schema;
    const defs = (schema.definitions ?? {}) as Record<string, Schema>;
    const op = (schema.properties as Record<string, Schema>).operation;
    const resolved = op ? resolveRef(op, defs) : undefined;
    const operations = resolved && Array.isArray(resolved.enum) ? (resolved.enum as string[]).join(', ') : '';
    lines.push(`| \`${action}\` | ${operations} | [operations/${action}.md](operations/${action}.md) |`);
  }
  return lines.join('\n') + '\n';
}

/** Every file that is generated, by path relative to `skill/astra`. */
export function generatedReferenceFiles(): Record<string, string> {
  const actions = operationActions();
  const files: Record<string, string> = { 'references/operations.md': renderIndex(actions) };
  for (const action of actions) files[`references/operations/${action}.md`] = renderAction(action);
  return files;
}

function listFiles(dir: string, base = dir): string[] {
  const out: string[] = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) out.push(...listFiles(full, base));
    else out.push(path.relative(base, full).split(path.sep).join('/'));
  }
  return out.sort();
}

/** The skill as it will be bundled: the hand-written files from disk, with the generated references in place of what is on disk. */
export function skillFiles(): Record<string, string> {
  const generated = generatedReferenceFiles();
  const files: Record<string, string> = {};
  for (const rel of listFiles(SKILL_DIR)) {
    if (rel.startsWith('references/operations')) continue;
    files[rel] = fs.readFileSync(path.join(SKILL_DIR, rel), 'utf8').replace(/\r\n/g, '\n');
  }
  Object.assign(files, generated);
  return Object.fromEntries(Object.entries(files).sort(([a], [b]) => a.localeCompare(b)));
}

export function renderBundle(files: Record<string, string>): string {
  const entries = Object.entries(files).map(([file, content]) => `  ${JSON.stringify(file)}: ${JSON.stringify(content)},`);
  return [
    '// Generated by scripts/gen-skill.ts from skill/astra/. Do not edit. Run `npm run gen:skill`.',
    '/** Every file of the ASTra skill, by path inside the skill folder. */',
    'export const SKILL_FILES: Readonly<Record<string, string>> = {',
    ...entries,
    '};',
    '',
  ].join('\n');
}

export function writeAll(): { files: number } {
  const files = skillFiles();
  for (const [rel, content] of Object.entries(generatedReferenceFiles())) {
    const target = path.join(SKILL_DIR, rel);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, content, 'utf8');
  }
  fs.writeFileSync(BUNDLE_FILE, renderBundle(files), 'utf8');
  return { files: Object.keys(files).length };
}

const entry = process.argv[1] ?? '';
if (entry.endsWith('gen-skill.ts') || entry.endsWith('gen-skill.js')) {
  const { files } = writeAll();
  process.stdout.write(`[gen-skill] wrote ${files} skill files and ${path.relative(REPO_ROOT, BUNDLE_FILE)}\n`);
}
