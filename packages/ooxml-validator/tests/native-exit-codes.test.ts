// Blind evaluation ISS-07: the standalone validator binary is a command of its own (it ships in the release
// archive beside astra). It must say "not valid" with its exit code, as the npm command does, and answer --help.
import { describe, it, expect } from 'vitest';
import { spawnSync } from 'node:child_process';
import { VALID_DOCX, INVALID_SCHEMA_DOCX, CORRUPT_ZIP_DOCX, validatorBinary } from './helpers.js';

const run = (args: string[]) => spawnSync(validatorBinary(), args, { encoding: 'utf8', timeout: 60_000 });

describe('the validator binary run on its own', () => {
  it('exits 0 for a valid file and 1 for a file that is not valid or cannot be read, with the JSON on stdout', () => {
    const valid = run([VALID_DOCX]);
    expect(valid.status).toBe(0);
    expect(JSON.parse(valid.stdout).ok).toBe(true);
    for (const file of [INVALID_SCHEMA_DOCX, CORRUPT_ZIP_DOCX]) {
      const bad = run([file]);
      expect(bad.status, file).toBe(1);
      expect(JSON.parse(bad.stdout).ok, file).toBe(false);
    }
  });

  it('answers --help and -h on stdout with exit 0, and refuses wrong arguments with exit 2', () => {
    for (const flag of ['--help', '-h']) {
      const help = run([flag]);
      expect(help.status, flag).toBe(0);
      expect(help.stdout).toContain('Usage: ooxml-validator <file>');
      expect(help.stdout).toContain('Exit codes');
    }
    expect(run([]).status).toBe(2);
    expect(run([VALID_DOCX, 'Office1999']).status).toBe(2);
  });
});
