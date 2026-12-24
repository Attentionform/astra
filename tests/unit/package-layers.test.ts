/** The npm packages are layers: the command line uses the server package, and both use the engine package. Nothing is copied into the layer above. */
import { describe, it, expect } from 'vitest';
import { readFileSync, existsSync, statSync } from 'node:fs';
import { resolve } from 'node:path';

const manifest = (pkg: string): { version: string; dependencies: Record<string, string> } => JSON.parse(readFileSync(resolve('packages', pkg, 'package.json'), 'utf8'));
const built = (file: string): string => readFileSync(resolve('packages', file), 'utf8');
const ours = (pkg: string): Record<string, string> => Object.fromEntries(Object.entries(manifest(pkg).dependencies).filter(([name]) => name.startsWith('@attentionform/')));

describe('package layers', () => {
  it('names each package below with the exact version of this release', () => {
    const v = manifest('engine').version;
    expect(ours('cli')).toEqual({ '@attentionform/astra-engine': v, '@attentionform/astra-mcp-server': v, '@attentionform/ooxml-validator': v });
    expect(ours('mcp-server')).toMatchObject({ '@attentionform/astra-engine': v });
    expect(ours('engine')).toEqual({ '@attentionform/ooxml-validator': v });
  });

  it.each(['cli/dist/cli.js', 'mcp-server/dist/serve.js', 'mcp-server/dist/index.js'])('%s loads the engine instead of holding a copy', (file) => {
    const code = built(file);
    expect(code).toContain('require("@attentionform/astra-engine/internal")');
    expect(code).not.toContain('require("@attentionform/astra-engine")');
    expect(code).not.toContain('class DocxParser');
    expect(statSync(resolve('packages', file)).size).toBeLessThan(900_000);
  });

  it('the command line loads the server instead of holding a copy', () => {
    expect(built('cli/dist/cli.js')).not.toContain('function startHttpServer');
  });

  it('every file that the built packages require exists in the engine package', () => {
    for (const file of ['cli/dist/cli.js', 'mcp-server/dist/serve.js']) {
      for (const [, sub] of built(file).matchAll(/(?:require|import)\("@attentionform\/astra-engine\/internal\/([^"]+)"\)/g)) {
        expect(existsSync(resolve('packages/engine/dist', `${sub}.js`)), sub).toBe(true);
      }
    }
  });

  it('the engine has one copy of each module', () => {
    expect(built('engine/dist/git.js')).toContain('require("./sandbox/paths")');
  });
});
