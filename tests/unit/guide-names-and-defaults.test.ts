/**
 * Bundled guide names say what they are (`corporate`, `legal`, `technical` and `default`), the old name `report` points to the new one, and
 * a guide that leaves a section out is normal: the sections that took the built-in defaults are listed in `defaultsUsed`, not as warnings.
 */
import { describe, it, expect } from 'vitest';
import { listBundledGuides, parseStyleGuide, resolveStyleGuide } from '../../packages/engine/src/internal';

describe('bundled guide names', () => {
  it('lists corporate, default, legal and technical', () => {
    expect(listBundledGuides()).toEqual(['corporate', 'default', 'legal', 'technical']);
  });

  it('resolves every listed name', () => {
    for (const name of listBundledGuides()) expect(resolveStyleGuide(name).config.palette.primary, name).toMatch(/^[0-9A-F]{6}$/);
  });

  it('refuses report and says it is corporate now', () => {
    let error: (Error & { code?: string }) | undefined;
    try { resolveStyleGuide('report'); } catch (err) { error = err as Error; }
    expect(error?.code).toBe('E_VALIDATION');
    expect(error?.message).toMatch(/'report' is now 'corporate'/);
    expect(error?.message).toMatch(/corporate, default, legal, technical/);
  });

  it('suggests the closest name for a typo', () => {
    let error: Error | undefined;
    try { resolveStyleGuide('technicl'); } catch (err) { error = err as Error; }
    expect(error?.message).toMatch(/did you mean 'technical'/);
  });
});

describe('a guide with sections left out', () => {
  const PARTIAL = '# Style Guide: Partial\n\n## Palette\n- Primary: #123456\n\n## Typography\n- Font Family: Georgia\n';

  it('has no warning for a missing section and lists it in defaultsUsed', () => {
    const { warnings, defaultsUsed } = parseStyleGuide(PARTIAL);
    expect(warnings.filter((w) => /missing/.test(w))).toEqual([]);
    expect(defaultsUsed).toEqual(expect.arrayContaining(['tables', 'callouts', 'codeBlocks', 'layout']));
    expect(defaultsUsed).not.toContain('palette');
    expect(defaultsUsed).not.toContain('typography');
  });

  it('keeps a warning for a real problem', () => {
    const { warnings } = parseStyleGuide(`${PARTIAL}\n## Tables\n- Header Fill: not-a-colour\n`);
    expect(warnings.some((w) => /Header Fill|headerFill/i.test(w))).toBe(true);
  });

  it('resolve passes defaultsUsed on', () => {
    expect(resolveStyleGuide('default').defaultsUsed).toEqual([]);
    expect(Array.isArray(resolveStyleGuide('technical').defaultsUsed)).toBe(true);
  });
});
