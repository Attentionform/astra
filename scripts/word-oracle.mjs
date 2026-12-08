#!/usr/bin/env node
/**
 * Checks documents against desktop Word. Run from WSL or Windows on a machine with Word; CI has none.
 *
 *   node scripts/word-oracle.mjs <out-dir> <a.docx> [b.docx ...] [--images] [--timeout <seconds>]
 *
 * For each document it writes <out-dir>/<name>/ with report.json, Word's opened, accepted and rejected forms as
 * .docx, and with --images one PNG per page drawn by Word, with and without markup, through a released ASTra
 * (pinned, so the picture does not depend on the code under test). Exit code 1 if Word could not open a file.
 */
import { execFileSync, spawnSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import AdmZip from 'adm-zip';

export const RENDERER_VERSION = '0.5.4';
const wsl = process.platform === 'linux';
const POWERSHELL = wsl ? '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe' : 'powershell.exe';

const powershell = (command) => execFileSync(POWERSHELL, ['-NoProfile', '-Command', command], { encoding: 'utf8' }).trim();
const toWindows = (path) => (wsl ? execFileSync('wslpath', ['-w', path], { encoding: 'utf8' }).trim() : path);
const fromWindows = (path) => (wsl ? execFileSync('wslpath', ['-u', path], { encoding: 'utf8' }).trim() : path);
const windowsTemp = () => fromWindows(powershell('[IO.Path]::GetTempPath()'));

/** Packs the "flat OPC" XML Word returns from a range into a normal .docx. */
export function flatToDocx(flat) {
  const zip = new AdmZip();
  const overrides = [];
  for (const part of flat.matchAll(/<pkg:part\b([^>]*)>(.*?)<\/pkg:part>/gs)) {
    const name = part[1].match(/pkg:name="([^"]+)"/)[1];
    const type = part[1].match(/pkg:contentType="([^"]+)"/)[1];
    const xml = part[2].match(/<pkg:xmlData[^>]*>(.*)<\/pkg:xmlData>/s);
    const binary = part[2].match(/<pkg:binaryData>(.*)<\/pkg:binaryData>/s);
    const data = xml
      ? Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml[1]}`, 'utf8')
      : Buffer.from(binary[1].replace(/\s+/g, ''), 'base64');
    zip.addFile(name.slice(1), data);
    if (!name.endsWith('.rels')) overrides.push(`<Override PartName="${name}" ContentType="${type}"/>`);
  }
  zip.addFile(
    '[Content_Types].xml',
    Buffer.from(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        `<Default Extension="png" ContentType="image/png"/>${overrides.join('')}</Types>`,
    ),
  );
  return zip.toBuffer();
}

/** Replaces the machine's user name, which Word writes into revisions and properties. */
export function withoutPersonalData(flat) {
  return flat
    .replace(/(<dc:creator>)[^<]*/g, '$1Reviewer')
    .replace(/(<cp:lastModifiedBy>)[^<]*/g, '$1Reviewer')
    .replace(/(<Company>)[^<]*/g, '$1')
    .replace(/(<Manager>)[^<]*/g, '$1')
    .replace(/\b(w:author|w15:author|w15:userId)="[^"]*"/g, '$1="Reviewer"')
    .replace(/\bw:initials="[^"]*"/g, 'w:initials="R"');
}

function stopOwnWord(dir) {
  const file = join(dir, 'word-pid.txt');
  if (!existsSync(file)) return;
  const pid = Number(readFileSync(file, 'utf8').trim());
  if (Number.isInteger(pid)) {
    powershell(`$p = Get-Process -Id ${pid} -ErrorAction SilentlyContinue; if ($p -and $p.ProcessName -eq 'WINWORD') { Stop-Process -Id ${pid} -Force }`);
  }
}

function renderer() {
  const dir = join(windowsTemp(), `astra-oracle-renderer-${RENDERER_VERSION}`);
  const entry = join(dir, 'node_modules', '@attentionform', 'astra', 'dist', 'cli.js');
  if (!existsSync(entry)) {
    mkdirSync(dir, { recursive: true });
    writeFileSync(join(dir, 'package.json'), '{"name":"oracle-renderer","private":true}\n');
    powershell(`Set-Location '${toWindows(dir)}'; npm.cmd install --no-audit --no-fund @attentionform/astra@${RENDERER_VERSION} | Out-Null`);
  }
  return toWindows(entry);
}

function drawPages(entry, work, name) {
  const pages = [];
  for (const [suffix, flags] of [['', ''], ['.markup', '--show-markup']]) {
    for (let page = 1; page <= 12; page++) {
      const file = `${name}${suffix}.p${page}.png`;
      const command = `Set-Location '${toWindows(work)}'; node '${entry}' visual '${name}.docx' --out '${file}' --renderer word --page ${page} --force ${flags}`;
      spawnSync(POWERSHELL, ['-NoProfile', '-Command', command], { timeout: 120_000, encoding: 'utf8' });
      const path = join(work, file);
      if (!existsSync(path)) break;
      // The renderer answers a page past the end with the last page again.
      const previous = pages.at(-1);
      if (page > 1 && previous && readFileSync(previous).equals(readFileSync(path))) break;
      pages.push(path);
    }
  }
  return pages;
}

export function askWord(docx, outDir, { images = false, timeoutSeconds = 90 } = {}) {
  const name = basename(docx).replace(/\.docx$/i, '');
  const out = resolve(outDir, name);
  const work = join(windowsTemp(), `astra-oracle-${process.pid}-${name}`.replace(/[^\w\\/:.~-]+/g, '_'));
  rmSync(work, { recursive: true, force: true });
  mkdirSync(work, { recursive: true });
  mkdirSync(out, { recursive: true });
  const script = join(dirname(fileURLToPath(import.meta.url)), 'word-oracle.ps1');
  copyFileSync(script, join(work, 'word-oracle.ps1'));
  copyFileSync(docx, join(work, 'in.docx'));
  const run = spawnSync(
    POWERSHELL,
    ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', toWindows(join(work, 'word-oracle.ps1')), '-Document', toWindows(join(work, 'in.docx')), '-Out', toWindows(work)],
    { timeout: timeoutSeconds * 1000, encoding: 'utf8' },
  );
  const hung = run.error?.code === 'ETIMEDOUT';
  if (hung) stopOwnWord(work);
  const reportFile = join(work, 'report.json');
  // No report at all means the script failed before it could ask Word; PowerShell's own message says why.
  const report = existsSync(reportFile)
    ? JSON.parse(readFileSync(reportFile, 'utf8').replace(/^\uFEFF/, ''))
    : { opened: false, error: (run.stderr || run.error?.message || '').trim().slice(0, 500) };
  report.hung = hung;
  report.document = basename(docx);
  for (const form of ['opened', 'accepted', 'rejected']) {
    const flat = join(work, `${form}.flat.xml`);
    if (existsSync(flat)) writeFileSync(join(out, `${form}.docx`), flatToDocx(withoutPersonalData(readFileSync(flat, 'utf8'))));
  }
  if (images && report.opened && !hung) {
    copyFileSync(docx, join(work, `${name}.docx`));
    report.images = drawPages(renderer(), work, name).map((path) => {
      copyFileSync(path, join(out, basename(path)));
      return join(out, basename(path));
    });
  }
  writeFileSync(join(out, 'report.json'), `${JSON.stringify(report, null, 2)}\n`);
  rmSync(work, { recursive: true, force: true });
  return report;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const images = args.includes('--images');
  const at = args.indexOf('--timeout');
  const timeoutSeconds = at === -1 ? 90 : Number(args[at + 1]);
  const [outDir, ...files] = args.filter((a, i) => !a.startsWith('--') && !(at !== -1 && i === at + 1));
  if (!outDir || files.length === 0) {
    console.error('usage: node scripts/word-oracle.mjs <out-dir> <a.docx> [...] [--images] [--timeout <seconds>]');
    process.exit(2);
  }
  let failed = false;
  for (const file of files) {
    const report = askWord(resolve(file), outDir, { images, timeoutSeconds });
    failed ||= !report.opened || report.hung;
    const types = report.revisions?.length ?? 0;
    console.log(
      `${report.opened && !report.hung ? 'OPENED' : report.hung ? 'HUNG  ' : 'FAILED'} ${report.document}: revisions=${types}` +
        ` accept-left=${report.accepted?.left ?? '-'} reject-left=${report.rejected?.left ?? '-'}` +
        (report.images ? ` images=${report.images.length}` : '') +
        (report.error ? ` error=${report.error}` : ''),
    );
  }
  const leftovers = readdirSync(windowsTemp()).filter((n) => n.startsWith(`astra-oracle-${process.pid}-`));
  if (leftovers.length) console.error(`temporary folders left: ${leftovers.length}`);
  process.exit(failed ? 1 : 0);
}
