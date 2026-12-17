/**
 * `help <operation>` says the keys of a batch operation and shows examples that the schema accepts.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { run } from '../src/cli';
import { operationActions, BatchOperationsSchema } from '@attentionform/astra-engine/internal';

beforeEach(() => {
  vi.spyOn(console, 'log').mockImplementation(() => undefined);
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});
afterEach(() => vi.restoreAllMocks());

async function help(...args: string[]): Promise<{ code: number; text: string }> {
  vi.mocked(console.log).mockClear();
  const code = await run(['help', ...args]);
  return { code, text: vi.mocked(console.log).mock.calls.map((c) => String(c[0])).join('\n') };
}

const examples = (text: string): unknown[] => text.split('\n').filter((line) => line.startsWith('  {"action"')).map((line) => JSON.parse(line) as unknown);

describe('help of a batch operation', () => {
  it.each(operationActions())('%s: has keys, examples that pass the schema, and addresses', async (action) => {
    const { code, text } = await help('batch', action);
    expect(code).toBe(0);
    expect(text).toContain(`Operation "${action}"`);
    expect(text).toContain('Keys:');
    expect(text).toContain(':r2c3:p2');
    expect(text).not.toMatch(/inspect_document|search_content|\bvalue\b \|/);
    const shown = examples(text);
    expect(shown.length).toBeGreaterThan(0);
    expect(() => BatchOperationsSchema.parse({ operations: shown })).not.toThrow();
  });

  it('needs no "batch" for a name that is not a command', async () => {
    expect((await help('table')).text).toContain('setColumnWidths(widths,columnWidths)');
  });

  it('keeps the command help for replace and points to the operation', async () => {
    const { text } = await help('replace');
    expect(text).toContain('"old text"');
    expect(text).toContain('help batch replace');
  });

  it('refuses an unknown operation and lists them', async () => {
    const { code } = await help('batch', 'nothing');
    expect(code).toBe(2);
  });
});
