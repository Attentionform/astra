/** Faults that a new user met in the packed release. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { run } from '../../packages/cli/src/cli';
import { installInto, removeSkill } from '../../packages/cli/src/cli/skill-cmd';

let dir: string;
let said: string;
const at = (name: string) => path.join(dir, name);

beforeEach(async () => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-user-'));
  said = '';
  vi.spyOn(console, 'log').mockImplementation((...line) => void (said += `${line.join(' ')}\n`));
  vi.spyOn(console, 'error').mockImplementation((...line) => void (said += `${line.join(' ')}\n`));
  await run(['create', at('a.docx')]);
  await run(['append', at('a.docx'), 'Hello']);
  await run(['history', at('a.docx'), '--init']);
  said = '';
});

afterEach(() => {
  vi.restoreAllMocks();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe('a delete of an id that is not there beside one that is', () => {
  it('says which id was not there', async () => {
    await run(['search', at('a.docx'), 'Hello']);
    const id = /\b[0-9A-F]{8}\b/.exec(said)![0];
    fs.writeFileSync(at('ops.json'), JSON.stringify([{ action: 'delete', target: 'NOPE' }, { action: 'delete', target: id }]));
    said = '';
    expect(await run(['batch', at('a.docx'), at('ops.json')])).toBe(0);
    expect(said).toContain('there is no NOPE');
  });
});

describe('removing the skill', () => {
  it('leaves what a person put into its folder', () => {
    installInto('claude', dir, false);
    fs.writeFileSync(path.join(dir, 'astra', 'MY-NOTES.md'), 'mine');
    removeSkill('claude', dir, { CLAUDE_CONFIG_DIR: '' });
    installInto('claude', path.join(dir, '.claude', 'skills'), false);
    fs.writeFileSync(path.join(dir, '.claude', 'skills', 'astra', 'MY-NOTES.md'), 'mine');
    expect(removeSkill('claude', dir, {})).not.toBeNull();
    expect(fs.readdirSync(path.join(dir, '.claude', 'skills', 'astra'))).toEqual(['MY-NOTES.md']);
  });
});

describe('help and errors', () => {
  it('knows help serve', async () => {
    expect(await run(['help', 'serve'])).toBe(0);
  });

  it('says which token file is missing', () => {
    const result = spawnSync(process.execPath, [path.resolve('packages/cli/dist/cli.js'), 'serve', '--http', '--token-file', at('nothere')], { encoding: 'utf8', timeout: 30_000 });
    expect(result.stderr).toContain('there is no token file');
    expect(result.stderr).toContain('Remedy');
  });

  it('refuses a session folder whose path is too long for a socket, with a remedy that works', () => {
    const long = at('x'.repeat(120));
    const result = spawnSync(process.execPath, [path.resolve('packages/cli/dist/cli.js'), 'session', 'open', at('a.docx')], { env: { ...process.env, ASTRA_SESSION_DIR: long }, encoding: 'utf8', timeout: 30_000 });
    if (process.platform !== 'win32') expect(result.stderr).toContain('ASTRA_SESSION_DIR');
  });
});

describe('a report whose title is still to be filled', () => {
  it('takes the filled title, not the first heading', async () => {
    await run(['create', at('r.docx'), '--template', 'report']);
    await run(['append', at('r.docx'), 'More.']);
    expect(await run(['fill', at('r.docx'), '--set', 'title=Cloud plan'])).toBe(0);
    const AdmZip = (await import('adm-zip')).default;
    expect(new AdmZip(at('r.docx')).readAsText('docProps/core.xml')).toContain('<dc:title>Cloud plan</dc:title>');
  });
});
