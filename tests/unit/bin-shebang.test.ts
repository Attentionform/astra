import { describe, it, expect } from 'vitest';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';

/** A program that a package installs as a command starts with a shebang, or the shell reads it as a shell script (seen as "Syntax error: ( unexpected" on the platform smoke job). */
const PACKAGES = path.resolve(__dirname, '..', '..', 'packages');

describe('built command files start with a shebang', () => {
  for (const name of readdirSync(PACKAGES)) {
    const manifest = path.join(PACKAGES, name, 'package.json');
    if (!existsSync(manifest)) continue;
    const bin = (JSON.parse(readFileSync(manifest, 'utf8')) as { bin?: string | Record<string, string> }).bin;
    const files = typeof bin === 'string' ? [bin] : Object.values(bin ?? {});
    for (const file of files) {
      const built = path.join(PACKAGES, name, file);
      it.runIf(existsSync(built))(`${name}: ${file}`, () => {
        expect(readFileSync(built, 'utf8').split('\n', 1)[0]).toMatch(/^#!\/usr\/bin\/env node/);
      });
    }
  }
});
