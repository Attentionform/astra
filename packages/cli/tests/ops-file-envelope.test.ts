/**
 * The envelope of an ops file names only what the command reads. A key it does not read (a typo, or the removed `rollbackOnError`) used to be
 * ignored, so the batch ran without the option the file asked for. Now the file is refused and the error names the key.
 */
import { describe, it, expect } from 'vitest';
import { parseOpsFile } from '../src/cli/batch-cmd';

const op = { action: 'replace', target: 'p1', text: 'x' };

describe('ops file envelope', () => {
  it('accepts a bare array and the keys the command reads', () => {
    expect(parseOpsFile(JSON.stringify([op])).operations).toHaveLength(1);
    const file = parseOpsFile(JSON.stringify({ operations: [op], sequential: false, maxSteps: 5, maxRatio: 100, maxUncompressedBytes: 1000 }));
    expect(file.sequential).toBe(false);
  });

  it.each(['rollbackOnError', 'maxStep', 'allowedDir'])('refuses the key %s and names it', (key) => {
    expect(() => parseOpsFile(JSON.stringify({ operations: [op], [key]: true }))).toThrow(new RegExp(`E_VALIDATION.*"${key}"`));
  });
});
