#!/usr/bin/env node
/**
 * Renders each built-in template, without a style guide and with each bundled guide that differs, and compares the page images with the
 * stored ones in `tests/render-baselines/`. A page that looks different fails the run: when the change is meant, store the new images in
 * the same commit. Run after `npm run build --workspace=@attentionform/astra-engine`.
 *
 *   node scripts/render-check.mjs              compare; exit 1 on any difference
 *   node scripts/render-check.mjs --update     store what renders now as the baseline
 *   node scripts/render-check.mjs --out DIR    also keep the rendered images there
 *
 * The baselines are made on the CI Linux runner: another LibreOffice or other fonts draw other pixels, so a local run is only comparable
 * with a baseline stored by a local run.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { comparePages } from './lib/png-ink.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);
const engine = require(path.join(root, 'packages', 'engine', 'dist', 'internal.js'));
const api = require(path.join(root, 'packages', 'engine', 'dist', 'index.js'));

const args = process.argv.slice(2);
const option = (name) => (args.includes(name) ? args[args.indexOf(name) + 1] : undefined);
const update = args.includes('--update');
const baselines = path.resolve(option('--baselines') ?? path.join(root, 'tests', 'render-baselines'));
const keep = option('--out') === undefined ? undefined : path.resolve(option('--out'));
const GUIDES = [undefined, 'corporate'];
const MAX_PAGES = 6;

const problems = [];
const seen = new Set();
const workDir = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-render-check-')));
try {
  for (const template of engine.TEMPLATE_NAMES) {
    for (const guide of GUIDES) {
      const name = guide === undefined ? template : `${template}-${guide}`;
      const options = guide === undefined ? {} : { guide: api.resolveStyleGuide(guide).config };
      const docx = engine.DocxParser.createNewDocument(template, options).rezip();
      const render = await engine.renderDocxToImages(docx, { format: 'png', dpi: 50, maxPages: MAX_PAGES, renderer: 'libreoffice', pdfToImage: 'poppler' });
      console.log(`${name}: ${render.totalPages} page(s)`);
      for (const [index, image] of render.images.entries()) {
        const file = `${name}-${index + 1}.png`;
        seen.add(file);
        const actual = fs.readFileSync(image.path);
        if (keep !== undefined) {
          fs.mkdirSync(keep, { recursive: true });
          fs.writeFileSync(path.join(keep, file), actual);
        }
        const stored = path.join(baselines, file);
        if (update) {
          fs.mkdirSync(baselines, { recursive: true });
          fs.writeFileSync(stored, actual);
        } else if (!fs.existsSync(stored)) problems.push(`${file}: no stored image`);
        else {
          const result = comparePages(fs.readFileSync(stored), actual);
          if (!result.same) problems.push(`${file}: ${result.reason}`);
        }
      }
    }
  }
  // A page that is gone is a change too.
  for (const file of fs.existsSync(baselines) ? fs.readdirSync(baselines).filter((f) => f.endsWith('.png')) : []) {
    if (seen.has(file)) continue;
    if (update) fs.rmSync(path.join(baselines, file));
    else problems.push(`${file}: the page is no longer rendered`);
  }
} finally {
  fs.rmSync(workDir, { recursive: true, force: true });
}

if (problems.length > 0) {
  console.error(`render-check: FAIL\n  ${problems.join('\n  ')}`);
  process.exit(1);
}
console.log(`render-check: ${update ? `stored ${seen.size} page images` : `PASS, ${seen.size} pages as stored`}`);
