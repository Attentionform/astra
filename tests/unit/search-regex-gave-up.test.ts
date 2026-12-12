/**
 * Bun, which the standalone program runs on, stops a runaway regular expression on its own and answers "no match". That answer is not a result: the search has to
 * say that the pattern was stopped, as it does under Node.
 */
import { describe, it, expect } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { GUARDED_EXEC_SOURCE } from '../../packages/engine/src/search';

type Exec = (re: { lastIndex: number; exec(text: string): unknown }, text: string, silentLimit: boolean, now: () => number) => unknown;
const exec = new Function(`return (${GUARDED_EXEC_SOURCE})`)() as Exec;

/** A pattern whose every run takes `ms` on the given clock and answers `answers` in turn. */
function fake(ms: number[], answers: unknown[]) {
  let clock = 0;
  let calls = 0;
  const re = { lastIndex: 7, exec(): unknown { const i = calls++; clock += ms[i]; re.lastIndex = 0; return answers[i]; } };
  return { re, now: () => clock, calls: () => calls };
}

describe('a regular expression that the engine gave up on', () => {
  it('is reported as gave up when "no match" took long twice', () => {
    const f = fake([400, 400], [null, null]);
    expect(exec(f.re, 'x', true, f.now)).toBe('gave-up');
    expect(f.calls()).toBe(2);
  });

  it('is a plain "no match" when it was quick, or slow only once', () => {
    const quick = fake([1], [null]);
    expect(exec(quick.re, 'x', true, quick.now)).toBeNull();
    const paused = fake([400, 1], [null, null]);
    expect(exec(paused.re, 'x', true, paused.now)).toBeNull();
  });

  it('keeps a match, however long it took, and never second-guesses Node', () => {
    const found = fake([400], [['b']]);
    expect(exec(found.re, 'x', true, found.now)).toEqual(['b']);
    const node = fake([400], [null]);
    expect(exec(node.re, 'x', false, node.now)).toBeNull();
    expect(node.calls()).toBe(1);
  });

  const bun = spawnSync('bun', ['--version'], { encoding: 'utf8' }).status === 0;
  const built = fs.existsSync(path.resolve('packages/engine/dist/search.js'));
  it.skipIf(!bun || !built)('under Bun says that the pattern was stopped, although a match exists that Bun did not reach', () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-bun-'));
    const script = path.join(dir, 'probe.js');
    const engine = JSON.stringify(path.resolve('packages/engine/dist/index.js'));
    const search = JSON.stringify(path.resolve('packages/engine/dist/search.js'));
    fs.writeFileSync(script, `const { DocxParser, composeDocument } = require(${engine});
const { searchDocument } = require(${search});
(async () => {
  const parser = DocxParser.createNewDocument('blank');
  await composeDocument(parser, 'a'.repeat(30) + ' !b\\n');
  const found = await searchDocument(parser, await parser.getAST(), '(a+)+ !$|b', { regex: true, timeoutMs: 20000 });
  console.log('found', found.total);
})().catch((e) => console.log(e.code));`);
    const run = spawnSync('bun', [script], { encoding: 'utf8', timeout: 60_000 });
    fs.rmSync(dir, { recursive: true, force: true });
    expect(run.stdout.trim()).toBe('E_QUOTA');
  });
});
