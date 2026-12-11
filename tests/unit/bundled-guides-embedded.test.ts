import { describe, it, expect, vi, afterEach } from 'vitest';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { resolveStyleGuide, listBundledGuides } from '../../packages/engine/src/style-guide/resolve';
import { BUNDLED_GUIDE_SOURCES } from '../../packages/engine/src/style-guide/bundled-guides.generated';

const engine = path.join(__dirname, '..', '..', 'packages', 'engine');

describe('the bundled style guides are part of the program', () => {
  afterEach(() => vi.restoreAllMocks());

  it('the embedded text is the text of templates/guides (run the engine build when this fails)', () => {
    const r = spawnSync(process.execPath, [path.join(engine, 'scripts', 'gen-bundled-guides.js'), '--check'], { encoding: 'utf8' });
    expect(r.status, r.stderr).toBe(0);
    const files = fs.readdirSync(path.join(engine, 'templates', 'guides')).filter((f) => f.endsWith('.md')).map((f) => f.replace(/\.md$/, '')).sort();
    expect(Object.keys(BUNDLED_GUIDE_SOURCES).sort()).toEqual(files);
  });

  it('every bundled guide resolves with no file on disk', () => {
    const names = Object.keys(BUNDLED_GUIDE_SOURCES);
    expect(names.sort()).toEqual(['corporate', 'legal', 'technical']);
    const read = vi.spyOn(fs, 'readFileSync').mockImplementation(() => { throw new Error('no files here'); });
    vi.spyOn(fs, 'existsSync').mockReturnValue(false);
    vi.spyOn(fs, 'readdirSync').mockImplementation(() => { throw new Error('no files here'); });
    for (const name of names) {
      const guide = resolveStyleGuide(name);
      expect(guide.config, name).toBeDefined();
      expect(guide.filePath).toContain('bundled');
    }
    // The list also names `default`, the built-in guide, which is part of the program as well.
    expect(listBundledGuides().sort()).toEqual([...names, 'default'].sort());
    expect(read).not.toHaveBeenCalled();
  });

  it('a guide that the user points to by path is still read from disk', () => {
    const dir = fs.mkdtempSync(path.join(fs.realpathSync(os.tmpdir()), 'guide-'));
    fs.writeFileSync(path.join(dir, 'mine.md'), '# Mine\n\n## Palette\n- primary: 112233\n');
    try {
      const guide = resolveStyleGuide(path.join(dir, 'mine.md'));
      expect(guide.filePath).toContain('mine.md');
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('an unknown name still lists what is available', () => {
    expect(() => resolveStyleGuide('nonesuch')).toThrow(/available: corporate, default, legal, technical/);
  });
});
