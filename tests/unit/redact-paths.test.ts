import { describe, expect, it } from 'vitest';
import os from 'node:os';
import path from 'node:path';
import { redactHostPaths } from '../../packages/engine/src/sandbox/paths';

/** A path with a space in it is hidden whole: no part of a folder or user name may stay behind. */
describe('host paths with spaces', () => {
  const R = '[redacted-path]';

  it('hides a known folder whole, whatever its name holds', () => {
    const known = ['/home/john/My Contracts', 'C:\\Users\\John Smith\\Client Files'];
    expect(redactHostPaths('outside the allowed directories (/home/john/My Contracts, /tmp/x)', undefined, known)).toBe(`outside the allowed directories (${R}, ${R})`);
    expect(redactHostPaths('use C:\\Users\\John Smith\\Client Files.', undefined, known)).toBe(`use ${R}.`);
  });

  it('hides the home folder of this computer whole, without being told', () => {
    const file = path.join(os.homedir(), 'Big Deals', 'a.docx');
    expect(redactHostPaths(`cannot read ${file}`)).toBe(`cannot read ${R}`);
  });

  it('hides folders with spaces on the way to a file, on every system', () => {
    for (const file of [
      '/home/john smith/work/a.docx',
      '/Users/x/Library/Application Support/Claude/a.json',
      'C:\\Users\\John Smith\\Documents\\a.docx',
      '\\\\server\\Shared Files\\team\\a.docx',
      '/srv/data/Old Client Files/2024/a.docx',
    ]) {
      expect(redactHostPaths(`cannot read ${file} now`), file).toBe(`cannot read ${R} now`);
    }
  });

  it('keeps the words around a path', () => {
    expect(redactHostPaths('open /tmp/a.docx and then /tmp/b.docx again')).toBe(`open ${R} and then ${R} again`);
    expect(redactHostPaths('/tmp/a.docx is read-only and/or locked')).toBe(`${R} is read-only and/or locked`);
    expect(redactHostPaths('wrote reports/tmp')).toBe('wrote reports/tmp');
  });

  it('keeps a path that the caller knows, whole', () => {
    const root = '/home/john/My Contracts';
    const keep = (found: string) => found.startsWith(root);
    expect(redactHostPaths(`remove ${root}/a.lock and /etc/passwd`, keep, [root])).toBe(`remove ${root}/a.lock and ${R}`);
  });
});

/** A folder that only starts like an allowed one is another folder. */
describe('a name that starts like a known folder', () => {
  const R = '[redacted-path]';
  const root = '/srv/team/My';
  const keep = (file: string) => file === root || file.startsWith(`${root}/`) || new RegExp(`^${root}[.,;:]+$`).test(file);
  const hidden = (text: string) => redactHostPaths(text, keep, [root]);

  it('is hidden whole', () => {
    for (const other of [`${root} Secret Folder/payroll.docx`, `${root}.bak/payroll.docx`, `${root}-old/a.docx`, `${root} (old)/a.docx`, `${root}+/a.docx`]) {
      expect(hidden(`cannot read ${other}`), other).toBe(`cannot read ${R}`);
    }
  });

  it('leaves the known folder, its contents and the sentence around it', () => {
    expect(hidden(`outside (${root}, ${root}/In It), sorry.`)).toBe(`outside (${root}, ${root}/In It), sorry.`);
    expect(hidden(`inside ${root} or ${root}/x.`)).toBe(`inside ${root} or ${root}/x.`);
    expect(hidden(`see ${root}: it is there`)).toBe(`see ${root}: it is there`);
  });

  it('hides a Windows path written with forward slashes, drive letter and all', () => {
    expect(redactHostPaths('see C:/Work/Ann/Secret/a.docx and C:/Users/Ann/a.docx now')).toBe(`see ${R} and ${R} now`);
    expect(redactHostPaths('see https://example.com/a')).toBe('see https://example.com/a');
  });
});


describe('harder names and texts', () => {
  const R = '[redacted-path]';
  const root = '/srv/team/My';
  const keep = (file: string) => file === root || file.startsWith(`${root}/`);
  const hidden = (text: string) => redactHostPaths(text, keep, [root]);

  it('hides a longer name whole, whatever spaces and brackets it has', () => {
    for (const other of [`${root} Secret (old)/payroll.docx`, `${root} (old) copy/payroll.docx`, `${root} (old) (v2)/payroll.docx`, `${root} One Two Three Four/payroll.docx`, '/srv/team/Secret (old)/payroll.docx']) {
      expect(hidden(`cannot read ${other}`), other).toBe(`cannot read ${R}`);
    }
  });

  it('still keeps a list of folders and the words between them', () => {
    expect(hidden(`outside (${root}, ${root}/a (1)/b)`)).toBe(`outside (${root}, ${root}/a (1)/b)`);
    expect(hidden(`inside ${root} or ${root}/x`)).toBe(`inside ${root} or ${root}/x`);
    expect(hidden(`inside ${root} (the folder you named)`)).toBe(`inside ${root} (the folder you named)`);
  });

  it('leaves a web address and an XML path as they are', () => {
    for (const text of ['see https://example.com/data/report and https://example.com/app/v1.', 'at /w:document[1]/w:body[1]/w:p[1]']) {
      expect(redactHostPaths(text), text).toBe(text);
    }
  });

  it('hides a path that is stuck to the word before it', () => {
    for (const text of [`see foo-${os.homedir()}/secret.docx`, `see foo_${os.homedir()}/secret.docx`, 'see foo./tmp/secret.docx', 'see foo-/home/bob/secret.docx', 'see foo/D:\\secret\\payroll.docx', 'see foo/D:/secret/payroll.docx', 'see https://example.com,/home/bob/secret.docx']) {
      expect(redactHostPaths(text), text).not.toMatch(/secret\./);
    }
  });

  it('takes no longer for long runs of punctuation', () => {
    const started = Date.now();
    for (const text of [`${root}${'.'.repeat(80_000)}x`, `${root}/${';'.repeat(80_000)}x`, `${root} ${'a '.repeat(40_000)}`, `${root}${' ('.repeat(40_000)}`]) hidden(text);
    expect(Date.now() - started).toBeLessThan(2_000);
  });

  it.skipIf(process.platform === 'win32')('hides a home folder that is set with a slash at its end', () => {
    const before = process.env.HOME;
    process.env.HOME = '/custom/ann/';
    try {
      expect(redactHostPaths('home is /custom/ann today')).toBe(`home is ${R} today`);
    } finally {
      process.env.HOME = before;
    }
  });
});
