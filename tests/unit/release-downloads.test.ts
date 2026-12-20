import * as fs from 'node:fs';
import * as path from 'node:path';
import { createRequire } from 'node:module';
import { describe, expect, it } from 'vitest';

/** The release workflow publishes downloads too: PyPI, the GitHub release and the container image (docs/releasing.md). */
const yaml = createRequire(import.meta.url)('js-yaml') as { load(text: string): unknown };
const text = fs.readFileSync(path.resolve(__dirname, '..', '..', '.github', 'workflows', 'release.yml'), 'utf8');
type Step = { run?: string; env?: Record<string, string>; uses?: string };
type Job = { needs?: string | string[]; if?: string; uses?: string; environment?: string; permissions?: Record<string, string>; steps?: Step[] };
const wf = yaml.load(text) as { on: { workflow_dispatch: { inputs: Record<string, { type: string; default: unknown; options?: string[] }> } }; jobs: Record<string, Job> };
const inputs = wf.on.workflow_dispatch.inputs;
const script = (job: string): string => (wf.jobs[job].steps ?? []).map((s) => s.run ?? '').join('\n');

describe('release workflow: downloads', () => {
  it('publishes none of them unless they are chosen', () => {
    expect(inputs.python).toMatchObject({ type: 'choice', default: 'none', options: ['none', 'check', 'testpypi', 'pypi'] });
    expect(inputs.github_release).toMatchObject({ type: 'boolean', default: false });
    expect(inputs.docker).toMatchObject({ type: 'boolean', default: false });
  });

  it('builds them from the same tested files, and a run with no npm package does not need the npm plan', () => {
    expect(wf.jobs.downloads.uses).toBe('./.github/workflows/standalone.yml');
    for (const job of ['python', 'github-release', 'image']) expect([wf.jobs[job].needs].flat()).toContain('downloads');
    for (const choice of ['inputs.all', 'inputs.cli', 'inputs.engine', 'inputs.mcp_server', 'inputs.validator_platforms', 'inputs.validator_wrapper']) expect(wf.jobs.plan.if).toContain(choice);
  });

  it('uploads to the real PyPI only outside a dry run, behind the environment that asks for approval', () => {
    expect(wf.jobs.python.environment).toContain("'pypi'");
    expect(wf.jobs.python.environment).toContain("'testpypi'");
    const upload = (wf.jobs.python.steps ?? []).filter((s) => s.run?.includes('twine upload'));
    expect(upload.length).toBe(1);
    expect(upload[0].run).toContain('DRY_RUN');
    // The validator goes first: the main package requires it.
    expect(upload[0].run!.indexOf('attentionform_astra_validator-')).toBeLessThan(upload[0].run!.indexOf('attentionform_astra-'));
  });

  it('gives a token to the upload step only', () => {
    const holders = Object.entries(wf.jobs).flatMap(([job, j]) => (j.steps ?? []).filter((s) => JSON.stringify(s.env ?? {}).includes('PYPI_API_TOKEN')).map(() => job));
    expect(holders).toEqual(['python']);
  });

  it('makes the GitHub release a draft with the archives, checksums and both installers', () => {
    const run = script('github-release');
    expect(run).toContain('--draft');
    for (const file of ['SHA256SUMS', 'install/install.sh', 'install/install.ps1']) expect(run).toContain(file);
    expect((wf.jobs['github-release'].steps ?? []).some((s) => s.uses?.startsWith('actions/attest-build-provenance@'))).toBe(true);
    expect(wf.jobs['github-release'].environment).toContain('release');
  });

  it('gives each job only the permissions it needs', () => {
    expect(wf.jobs.python.permissions).toEqual({ contents: 'read' });
    expect(wf.jobs['github-release'].permissions).toEqual({ contents: 'write', 'id-token': 'write', attestations: 'write' });
    expect(wf.jobs.image.permissions).toEqual({ contents: 'read', packages: 'write' });
  });

  it('builds the program with the Bun that its licence notices name', () => {
    const read = (file: string) => fs.readFileSync(path.resolve(__dirname, '..', '..', file), 'utf8');
    const pins = [...read('.github/workflows/standalone.yml').matchAll(/bun-version:\s*'([^']+)'/g)].map((m) => m[1]);
    expect(pins.length).toBeGreaterThan(0);
    for (const pin of pins) expect(read('packaging/BUN-NOTICES.md')).toContain(`bun-v${pin}\``);
  });
});

describe('a dry run', () => {
  it('asks for no environment: an empty string before || would still pick the protected one', () => {
    const text = require('node:fs').readFileSync(require('node:path').resolve(__dirname, '../../.github/workflows/release.yml'), 'utf8') as string;
    expect(text).not.toMatch(/&& '' \|\|/);
    expect(text.match(/!inputs\.dry_run && 'release' \|\| ''/g)).toHaveLength(2);
  });
});
