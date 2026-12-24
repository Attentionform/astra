import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { spawn, spawnSync, type ChildProcess } from 'node:child_process';
import { chmodSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync, copyFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';

/**
 * The release archives (scripts/package-standalone.mjs) and the installers (install/install.sh, install/install.ps1).
 * The program inside is a small stand-in script that prints its version, so no build is needed: what is tested is the packing, the checksum
 * handling, pinning, upgrade, failure and uninstall.
 */
const REPO = path.resolve(__dirname, '..', '..');
const PACK = path.join(REPO, 'scripts', 'package-standalone.mjs');
const INSTALL_SH = path.join(REPO, 'install', 'install.sh');
const INSTALL_PS1 = path.join(REPO, 'install', 'install.ps1');
const cpu = process.arch === 'arm64' ? 'arm64' : 'x64';
const hostTarget = `${process.platform === 'darwin' ? 'darwin' : 'linux'}-${cpu}`;
const unix = process.platform === 'linux' || process.platform === 'darwin';

/** The licence files that every release archive holds (row 44: Bun, the LGPL libraries in it, the bundled packages and the .NET runtime). */
const LICENCES = ['LICENSE', 'NOTICE', 'THIRD_PARTY_NOTICES.md', 'BUN-NOTICES.md', 'LGPL-2.0.txt', 'LGPL-2.1.txt', 'BUNDLED-NOTICES.txt', 'DOTNET-LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT'];

/** The notice files that the build leaves beside the program and the validator. */
function noticesBeside(astra: string, validator: string): void {
  writeFileSync(`${astra}.notices.txt`, 'notices of the bundled packages\n');
  for (const f of ['DOTNET-LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT']) writeFileSync(path.join(path.dirname(validator), f), `${f}\n`);
}

function standIn(dir: string, name: string, version: string): string {
  const file = path.join(dir, name);
  writeFileSync(file, `#!/bin/sh\necho "astra ${version}"\n`);
  chmodSync(file, 0o755);
  return file;
}

/** A release folder in the layout of GitHub releases, holding `versions` for `target`. */
function makeRelease(root: string, target: string, versions: string[], latest: string): string {
  for (const v of versions) {
    const out = path.join(root, 'download', `v${v}`);
    mkdirSync(out, { recursive: true });
    const stub = path.join(root, `stub-${v}`);
    mkdirSync(stub, { recursive: true });
    const exe = target.startsWith('win32');
    const astra = exe ? path.join(stub, 'astra.exe') : standIn(stub, 'astra', v);
    const validator = exe ? path.join(stub, 'ooxml-validator.exe') : standIn(stub, 'ooxml-validator', v);
    if (exe) { writeFileSync(astra, 'MZ'); writeFileSync(validator, 'MZ'); }
    noticesBeside(astra, validator);
    const r = spawnSync(process.execPath, [PACK, '--target', target, '--binary', astra, '--validator', validator, '--version', v, '--out-dir', out], { encoding: 'utf8' });
    if (r.status !== 0) throw new Error(`package failed: ${r.stdout}${r.stderr}`);
  }
  mkdirSync(path.join(root, 'latest'), { recursive: true });
  // A copy for the Windows builds: under WSL, Windows PowerShell cannot follow a Linux link on a Windows drive.
  if (target.startsWith('win32')) cpSync(path.join(root, 'download', `v${latest}`), path.join(root, 'latest', 'download'), { recursive: true });
  else symlinkSync(path.join('..', 'download', `v${latest}`), path.join(root, 'latest', 'download'));
  return root;
}

describe('release archives', () => {
  let dir: string;
  beforeAll(() => { dir = mkdtempSync(path.join(tmpdir(), 'astra-pack-test-')); });
  afterAll(() => rmSync(dir, { recursive: true, force: true }));

  it.runIf(unix)('holds the program, the validator and the licences, and SHA256SUMS matches', () => {
    const release = makeRelease(path.join(dir, 'a'), hostTarget, ['1.2.3'], '1.2.3');
    const archive = path.join(release, 'download', 'v1.2.3', `astra-1.2.3-${hostTarget}.tar.gz`);
    const listing = spawnSync(process.platform === 'win32' ? path.join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'tar.exe') : 'tar', ['-tzf', archive], { encoding: 'utf8' }).stdout;
    for (const f of ['astra', 'ooxml-validator', ...LICENCES]) expect(listing).toContain(`astra-1.2.3-${hostTarget}/${f}\n`);
    const sums = readFileSync(path.join(release, 'download', 'v1.2.3', 'SHA256SUMS'), 'utf8');
    const sha = spawnSync('sha256sum', [archive], { encoding: 'utf8' }).stdout.split(' ')[0];
    expect(sums).toBe(`${sha}  astra-1.2.3-${hostTarget}.tar.gz\n`);
  });

  it.runIf(unix)('refuses to pack without the notices of the bundled packages or of the .NET runtime', () => {
    for (const missing of ['BUNDLED', 'DOTNET']) {
      const stub = path.join(dir, `no-${missing}`);
      mkdirSync(stub, { recursive: true });
      const astra = standIn(stub, 'astra', '1.0.0');
      const validator = standIn(stub, 'ooxml-validator', '1.0.0');
      noticesBeside(astra, validator);
      rmSync(missing === 'BUNDLED' ? `${astra}.notices.txt` : path.join(stub, 'DOTNET-LICENSE.TXT'));
      const r = spawnSync(process.execPath, [PACK, '--target', hostTarget, '--binary', astra, '--validator', validator, '--version', '1.0.0', '--out-dir', path.join(stub, 'out')], { encoding: 'utf8' });
      expect(r.status).toBe(1);
      expect(r.stderr).toContain('Remedy');
    }
  });

  it('refuses an unknown target and a missing binary with a remedy', () => {
    const a = spawnSync(process.execPath, [PACK, '--target', 'plan9-x64', '--binary', PACK], { encoding: 'utf8' });
    expect(a.status).toBe(1);
    expect(a.stderr).toContain('Remedy');
    const b = spawnSync(process.execPath, [PACK, '--target', hostTarget, '--binary', path.join(dir, 'nope')], { encoding: 'utf8' });
    expect(b.status).toBe(1);
    expect(b.stderr).toContain('npm run build:standalone');
  });

  it('keeps one line per archive when it runs for several targets', () => {
    const out = path.join(dir, 'multi');
    const stub = path.join(dir, 'multi-stub');
    mkdirSync(stub, { recursive: true });
    const exe = standIn(stub, 'astra', '1.0.0');
    noticesBeside(exe, standIn(stub, 'ooxml-validator', '1.0.0'));
    for (const t of ['linux-x64', 'linux-arm64', 'linux-x64']) {
      const r = spawnSync(process.execPath, [PACK, '--target', t, '--binary', exe, '--validator', exe, '--version', '1.0.0', '--out-dir', out], { encoding: 'utf8' });
      expect(r.status, r.stderr).toBe(0);
    }
    const lines = readFileSync(path.join(out, 'SHA256SUMS'), 'utf8').trim().split('\n');
    expect(lines.map((l) => l.split('  ')[1])).toEqual(['astra-1.0.0-linux-arm64.tar.gz', 'astra-1.0.0-linux-x64.tar.gz']);
  });
});

describe.runIf(unix)('install.sh', () => {
  let dir: string;
  let release: string;
  let env: NodeJS.ProcessEnv;
  const sh = (args: string[], extra: NodeJS.ProcessEnv = {}) =>
    spawnSync('sh', [INSTALL_SH, ...args], { encoding: 'utf8', env: { ...env, ...extra } });

  beforeAll(() => {
    dir = mkdtempSync(path.join(tmpdir(), 'astra-install-test-'));
    release = makeRelease(path.join(dir, 'rel'), hostTarget, ['1.0.0', '1.1.0'], '1.1.0');
    env = { ...process.env, ASTRA_DOWNLOAD_BASE: `file://${release}`, ASTRA_VERSION: '', ASTRA_INSTALL_DIR: '' };
  });
  afterAll(() => rmSync(dir, { recursive: true, force: true }));

  const version = (bin: string) => spawnSync(path.join(bin, 'astra'), ['--version'], { encoding: 'utf8' }).stdout.trim();

  it('installs the latest release, with the validator beside the program', () => {
    const bin = path.join(dir, 'a', 'bin');
    const r = sh(['--dir', bin]);
    expect(r.status, r.stderr).toBe(0);
    expect(version(bin)).toBe('astra 1.1.0');
    expect(existsSync(path.join(bin, 'ooxml-validator'))).toBe(true);
    expect(r.stdout).toContain('installed astra 1.1.0');
  });

  it('pins a version, then upgrades by running again', () => {
    const bin = path.join(dir, 'b', 'bin');
    expect(sh(['--version', '1.0.0', '--dir', bin]).status).toBe(0);
    expect(version(bin)).toBe('astra 1.0.0');
    expect(sh(['--dir', bin]).status).toBe(0);
    expect(version(bin)).toBe('astra 1.1.0');
    expect(sh([], { ASTRA_VERSION: '1.0.0', ASTRA_INSTALL_DIR: bin }).status).toBe(0);
    expect(version(bin)).toBe('astra 1.0.0');
  });

  it('refuses a download whose checksum is wrong and leaves the installed program alone', () => {
    const bin = path.join(dir, 'c', 'bin');
    expect(sh(['--version', '1.0.0', '--dir', bin]).status).toBe(0);
    const bad = path.join(dir, 'bad');
    const tagged = path.join(bad, 'download', 'v1.1.0');
    mkdirSync(tagged, { recursive: true });
    for (const f of [`astra-1.1.0-${hostTarget}.tar.gz`, 'SHA256SUMS']) copyFileSync(path.join(release, 'download', 'v1.1.0', f), path.join(tagged, f));
    writeFileSync(path.join(tagged, `astra-1.1.0-${hostTarget}.tar.gz`), 'not the archive');
    const r = sh(['--version', '1.1.0', '--dir', bin], { ASTRA_DOWNLOAD_BASE: `file://${bad}` });
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('checksum mismatch');
    expect(r.stderr).toContain('Nothing was installed');
    expect(version(bin)).toBe('astra 1.0.0');
  });

  it('fails with a message for a missing version, a bad version, a missing target and an unknown option', () => {
    const bin = path.join(dir, 'd', 'bin');
    const missing = sh(['--version', '9.9.9', '--dir', bin]);
    expect(missing.status).toBe(1);
    expect(missing.stderr).toContain('cannot download');
    expect(sh(['--version', 'abc', '--dir', bin]).stderr).toContain('is not a version');
    expect(sh(['--bogus']).stderr).toContain('unknown option');
    const other = path.join(dir, 'other');
    makeRelease(other, hostTarget === 'linux-x64' ? 'linux-arm64' : 'linux-x64', ['1.0.0'], '1.0.0');
    const r = sh(['--dir', bin], { ASTRA_DOWNLOAD_BASE: `file://${other}` });
    expect(r.status).toBe(1);
    expect(r.stderr).toContain(`no build for ${hostTarget}`);
    expect(existsSync(bin)).toBe(false);
  });

  it('installs from a file:// address with wget only, keeps the licence beside the program, and uninstall removes it (blind evaluation ISS-08)', () => {
    // A PATH with the tools of the script and a wget that cannot read file:// (as the real one cannot), and no curl.
    const tools = path.join(dir, 'tools');
    mkdirSync(tools, { recursive: true });
    for (const name of ['sh', 'tar', 'mktemp', 'grep', 'head', 'cut', 'sed', 'mv', 'cp', 'chmod', 'mkdir', 'rm', 'uname', 'sha256sum', 'shasum', 'gzip', 'cat', 'printf', 'dirname', 'basename', 'tr']) {
      const found = spawnSync('sh', ['-c', `command -v ${name}`], { encoding: 'utf8' }).stdout.trim();
      if (found && !existsSync(path.join(tools, name))) symlinkSync(found, path.join(tools, name));
    }
    writeFileSync(path.join(tools, 'wget'), '#!/bin/sh\necho "wget: unsupported scheme" >&2\nexit 1\n');
    chmodSync(path.join(tools, 'wget'), 0o755);
    const bin = path.join(dir, 'w', 'bin');
    const r = sh(['--dir', bin], { PATH: tools });
    expect(r.status, r.stderr).toBe(0);
    expect(version(bin)).toBe('astra 1.1.0');
    // In a folder of their own: a program folder is shared with other tools, which may have a LICENSE there.
    for (const f of LICENCES) expect(existsSync(path.join(bin, 'astra-licenses', f)), f).toBe(true);
    expect(existsSync(path.join(bin, 'LICENSE'))).toBe(false);
    writeFileSync(path.join(bin, 'LICENSE'), 'of another tool');
    expect(sh(['--uninstall', '--dir', bin]).status).toBe(0);
    expect(existsSync(path.join(bin, 'astra-licenses'))).toBe(false);
    expect(readFileSync(path.join(bin, 'LICENSE'), 'utf8')).toBe('of another tool');
  });

  it('refuses a value with a line break, and a version that only looks like one', () => {
    const bin = path.join(dir, 'n', 'bin');
    for (const args of [['--allowed-dir', 'a\n--yes'], ['--allowed-dir=a\n--yes'], ['--assistants', 'claude\n--no-mcp']]) {
      const r = sh([...args, '--dir', bin]);
      expect(r.status, args.join(' ')).toBe(1);
      expect(r.stderr).toContain('takes one line');
    }
    for (const bad of ['1a.2.3', '1.2.3-x', '1.2.3\n4']) expect(sh(['--version', bad, '--dir', bin]).status, bad).toBe(1);
    expect(existsSync(bin)).toBe(false);
  });

  it('uninstalls, and an uninstall with nothing installed is not an error', () => {
    const bin = path.join(dir, 'e', 'bin');
    expect(sh(['--dir', bin]).status).toBe(0);
    expect(sh(['--uninstall', '--dir', bin]).status).toBe(0);
    expect(existsSync(path.join(bin, 'astra'))).toBe(false);
    expect(existsSync(path.join(bin, 'ooxml-validator'))).toBe(false);
    expect(sh(['--uninstall', '--dir', bin]).status).toBe(0);
  });
});

const powershell = (() => {
  const r = spawnSync('powershell.exe', ['-NoProfile', '-Command', '$PSVersionTable.PSVersion.Major'], { encoding: 'utf8' });
  return r.status === 0 ? 'powershell.exe' : spawnSync('pwsh', ['-NoProfile', '-Command', '1'], { encoding: 'utf8' }).status === 0 ? 'pwsh' : null;
})();

// The script picks the build for the processor it runs on, so the test release has the build for this one.
const windowsTarget = process.arch === 'arm64' ? 'win32-arm64' : 'win32-x64';

describe.runIf(powershell !== null)('install.ps1', () => {
  // Under WSL the script runs in Windows PowerShell, so files it reads must be on a Windows drive and named with Windows paths.
  const wsl = process.platform === 'linux' && powershell === 'powershell.exe';
  let dir: string;
  let release: string;
  // PowerShell 7 has no file: downloads (Windows PowerShell has), so there the releases are served over HTTP by a small server in another process.
  let server: ChildProcess | null = null;
  let httpBase = '';
  const win = (p: string) => (wsl ? spawnSync('wslpath', ['-w', p], { encoding: 'utf8' }).stdout.trim() : p);
  const baseOf = (folder: string): string => (httpBase ? `${httpBase}/${path.basename(folder)}` : `file:///${win(folder).replace(/\\/g, '/')}`);
  const ps = (args: string[], base?: string) => {
    const script = win(INSTALL_PS1);
    const cmd = `$env:ASTRA_DOWNLOAD_BASE='${base ?? baseOf(release)}'; $env:ASTRA_VERSION=''; & '${script}' ${args.join(' ')}; exit $LASTEXITCODE`;
    // A call that hangs is stopped and reported with what it printed, so a slow or stuck runner names the step instead of timing out the whole test.
    const r = spawnSync(powershell as string, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', cmd], { encoding: 'utf8', timeout: 100_000, stdio: ['ignore', 'pipe', 'pipe'] });
    if (r.error) r.stderr = `${r.stderr ?? ''}\npowershell: ${r.error.message} (script ${args.join(' ')})`;
    return r;
  };

  beforeAll(async () => {
    const parent = wsl ? '/mnt/c/Windows/Temp' : tmpdir();
    dir = mkdtempSync(path.join(parent, 'astra-ps-test-'));
    release = makeRelease(path.join(dir, 'rel'), windowsTarget, ['1.0.0', '1.1.0'], '1.1.0');
    if (powershell === 'pwsh') {
      const code =
        "const http=require('http'),fs=require('fs'),path=require('path');const root=process.argv[1];" +
        "http.createServer((q,r)=>{const f=path.join(root,decodeURIComponent(q.url.split('?')[0]));" +
        "if(!f.startsWith(root)||!fs.existsSync(f)||fs.statSync(f).isDirectory()){r.writeHead(404);r.end();return;}r.writeHead(200);fs.createReadStream(f).pipe(r);})" +
        ".listen(0,'127.0.0.1',function(){console.log(this.address().port)})";
      server = spawn(process.execPath, ['-e', code, dir], { stdio: ['ignore', 'pipe', 'inherit'] });
      httpBase = await new Promise<string>((resolve, reject) => {
        server!.stdout!.once('data', (d) => resolve(`http://127.0.0.1:${String(d).trim()}`));
        server!.once('error', reject);
      });
    }
  });
  afterAll(() => {
    server?.kill();
    rmSync(dir, { recursive: true, force: true });
  });

  it('installs, pins, upgrades, refuses a bad checksum and uninstalls', () => {
    const bin = path.join(dir, 'bin');
    const first = ps(['-Dir', `'${win(bin)}'`, '-NoPath']);
    expect(first.status, `${first.stdout}\n${first.stderr}`).toBe(0);
    expect(existsSync(path.join(bin, 'astra.exe'))).toBe(true);
    expect(existsSync(path.join(bin, 'ooxml-validator.exe'))).toBe(true);
    expect(ps(['-Version', '1.0.0', '-Dir', `'${win(bin)}'`, '-NoPath']).status).toBe(0);
    const missing = ps(['-Version', '9.9.9', '-Dir', `'${win(bin)}'`, '-NoPath']);
    expect(missing.status).toBe(1);
    expect(missing.stderr).toContain('cannot download');
    expect(ps(['-Version', 'abc', '-Dir', `'${win(bin)}'`, '-NoPath']).stderr).toContain('is not a version');

    const bad = path.join(dir, 'bad', 'download', 'v1.1.0');
    mkdirSync(bad, { recursive: true });
    copyFileSync(path.join(release, 'download', 'v1.1.0', 'SHA256SUMS'), path.join(bad, 'SHA256SUMS'));
    writeFileSync(path.join(bad, `astra-1.1.0-${windowsTarget}.zip`), 'not the archive');
    const before = readFileSync(path.join(bin, 'astra.exe'));
    const r = ps(['-Version', '1.1.0', '-Dir', `'${win(bin)}'`, '-NoPath'], baseOf(path.join(dir, 'bad')));
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('checksum mismatch');
    expect(readFileSync(path.join(bin, 'astra.exe')).equals(before)).toBe(true);

    expect(ps(['-Uninstall', '-Dir', `'${win(bin)}'`, '-NoPath']).status).toBe(0);
    expect(existsSync(path.join(bin, 'astra.exe'))).toBe(false);
  }, 600_000);

  const run = (command: string) => spawnSync(powershell as string, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', command], { encoding: 'utf8', timeout: 100_000, stdio: ['ignore', 'pipe', 'pipe'] });

  it('piped into iex, a failure keeps the window open and says why', () => {
    const r = run(`$env:ASTRA_DOWNLOAD_BASE='${baseOf(release)}'; $env:ASTRA_VERSION='9.9.9'; $env:ASTRA_INSTALL_DIR='${win(path.join(dir, 'iex'))}'; Get-Content -Raw '${win(INSTALL_PS1)}' | Invoke-Expression; 'still here'`);
    expect(r.stdout).toContain('still here');
    expect(r.stderr).toContain('cannot download');
  }, 300_000);

  // A running program that cannot be deleted is a Windows matter; PowerShell on Linux or macOS has neither it nor the program used here.
  it.runIf(powershell === 'powershell.exe')('uninstalls while the program is running', () => {
    const bin = path.join(dir, 'running');
    mkdirSync(bin, { recursive: true });
    const program = win(path.join(bin, 'astra.exe'));
    const r = run(`Copy-Item "$env:SystemRoot\\System32\\PING.EXE" '${program}'; $p = Start-Process -FilePath '${program}' -ArgumentList '-n','30','127.0.0.1' -PassThru -WindowStyle Hidden; try { Start-Sleep -Milliseconds 500; & '${win(INSTALL_PS1)}' -Uninstall -NoPath -Dir '${win(bin)}'; $code = $LASTEXITCODE } finally { Stop-Process -Id $p.Id -Force }; exit $code`);
    expect(r.status, `${r.stdout}\n${r.stderr}`).toBe(0);
    expect(r.stdout).toContain('still running');
    expect(existsSync(path.join(bin, 'astra.exe'))).toBe(false);
  }, 300_000);
});

describe.skipIf(process.platform === 'win32')('a release address in plain HTTP', () => {
  it('is refused before anything is fetched', () => {
    const r = spawnSync('sh', [path.resolve('install/install.sh'), '--no-setup'], { encoding: 'utf8', env: { ...process.env, ASTRA_DOWNLOAD_BASE: 'http://example.com/releases' }, timeout: 30_000 });
    expect(r.status).toBe(2);
    expect(r.stderr).toContain('https://');
  });
});
