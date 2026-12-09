import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const root = join(__dirname, '..', '..', 'packages', 'engine');
const surface = JSON.parse(readFileSync(join(root, 'api-surface.json'), 'utf8')) as Record<string, { values: string[]; types: string[] }>;
const readme = readFileSync(join(root, 'README.md'), 'utf8');

describe('the engine README counts what the package exports', () => {
  it('the main entry point: functions, classes and constants, and types', () => {
    const row = readme.split('\n').find((l) => l.startsWith('| `@attentionform/astra-engine` |'))!;
    expect(row).toBeDefined();
    expect(row).toContain(`${surface['.'].values.length} functions, classes and constants, and ${surface['.'].types.length} types`);
  });

  it('the history entry point', () => {
    const row = readme.split('\n').find((l) => l.startsWith('| `@attentionform/astra-engine/history` |'))!;
    expect(row).toContain(`(${surface['./history'].values.length} functions and constants, ${surface['./history'].types.length} types)`);
  });
});
