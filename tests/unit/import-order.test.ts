/**
 * A template runs on the operation engine and the parser, and the engine loads the parser, which loads the templates. That cycle is fine only when
 * nothing is used while a module loads, so a template must build whichever module a program imports first (ISS-06: before, the engine had to be
 * imported first, and a program that imported the parser or the template catalog crashed).
 */
import { describe, expect, it, vi } from 'vitest';

const ENTRIES = ['parser', 'templates/catalog', 'templates/index', 'templates/recipes/run', 'operation-schema', 'operation-engine', 'index', 'internal'];

describe('the first module that is imported', () => {
  for (const entry of ENTRIES) {
    it(`${entry}: every template builds`, async () => {
      vi.resetModules();
      await import(`../../packages/engine/src/${entry}`);
      const { DocxParser } = await import('../../packages/engine/src/parser');
      const { RECIPES } = await import('../../packages/engine/src/templates');
      for (const name of ['blank', ...Object.keys(RECIPES)]) {
        expect(DocxParser.createNewDocument(name).readAST().sections.length, name).toBeGreaterThan(0);
      }
    }, 60_000);
  }
});
