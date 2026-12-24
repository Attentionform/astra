/** `astra doctor`: says what works on this machine and, for each missing piece, how to get it. */
import { assistantChecks } from './entries';
import { copyChecks } from './copies';
import { currentEnv, type Env } from './mcp-register';
import * as fs from 'fs';
import * as path from 'path';
import { DocxParser, getVisualBackendStatus, type VisualBackendStatus } from '@attentionform/astra-engine/internal';
import { CLI_NAME, CLI_VERSION, EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { findConfigFile, readConfig } from './project-config';

export interface DoctorCheck {
  name: string;
  /** `ok` works; `missing` is an optional piece that is not there; `broken` stops ASTra from doing its work. */
  state: 'ok' | 'missing' | 'broken';
  detail: string;
  /** What to do, for a check that is not `ok`. */
  remedy?: string;
}

const EXIT_BROKEN = 1;

/** The install command for this system, for the programs that draw pages. */
export function previewRemedy(platform: NodeJS.Platform, missing: readonly string[]): string {
  const office = missing.includes('soffice');
  const poppler = missing.includes('pdftoppm');
  if (platform === 'darwin') {
    return [office ? 'brew install --cask libreoffice' : '', poppler ? 'brew install poppler' : ''].filter(Boolean).join(' && ');
  }
  if (platform === 'win32') {
    return [office ? 'winget install TheDocumentFoundation.LibreOffice (or install Microsoft Word)' : '', poppler ? 'scoop install poppler' : ''].filter(Boolean).join('; ');
  }
  return `sudo apt install ${[office ? 'libreoffice' : '', poppler ? 'poppler-utils' : ''].filter(Boolean).join(' ')} (or the same packages of your distribution)`;
}

export function previewCheck(status: VisualBackendStatus, platform: NodeJS.Platform = process.platform): DoctorCheck {
  const name = 'Page images and PDF';
  if (status.available) {
    const drawn = status.backend === 'word' ? 'Microsoft Word' : 'LibreOffice';
    return { name, state: 'ok', detail: `drawn by ${drawn}` };
  }
  const what = status.missing.map((m) => (m === 'soffice' ? 'LibreOffice' : 'Poppler (pdftoppm)')).join(' and ');
  return {
    name,
    state: 'missing',
    detail: `${what} not found; reading and editing work without ${status.missing.length > 1 ? 'them' : 'it'}`,
    remedy: previewRemedy(platform, status.missing),
  };
}

async function validatorCheck(): Promise<DoctorCheck> {
  const name = 'Word file validator';
  try {
    const parser = DocxParser.createNewDocument('blank');
    const result = await parser.validateOOXML();
    if (result.ok) return { name, state: 'ok', detail: 'runs' };
    return { name, state: 'broken', detail: `refused a new blank document: ${String(result.errors?.[0]?.description ?? 'unknown error')}`, remedy: `install ${CLI_NAME} again` };
  } catch (err: unknown) {
    const remedy = (err as { remedy?: string } | null)?.remedy;
    const own = process.env.OOXML_VALIDATOR_CLI?.trim();
    const fix = own ? 'OOXML_VALIDATOR_CLI names the validator to run: fix the path or unset it' : remedy ?? `install ${CLI_NAME} again with its optional packages`;
    return { name, state: 'broken', detail: err instanceof Error ? err.message : String(err), remedy: fix };
  }
}

function historyCheck(env: NodeJS.ProcessEnv = process.env): DoctorCheck {
  const name = 'Version history';
  const folder = env.ASTRA_HISTORY_DIR?.trim();
  if (!folder) return { name, state: 'ok', detail: 'assistants (MCP) and the Python SDK keep it for every document they open, in a .astra folder beside it; command-line edits only after `astra history <file> --init`' };
  const at = path.resolve(folder);
  try {
    // Only looked at: a folder that is not there yet is made on first use, below the nearest folder that is.
    let there = at;
    while (!fs.existsSync(there) && path.dirname(there) !== there) there = path.dirname(there);
    if (!fs.statSync(there).isDirectory()) throw new Error(`${there} is not a folder`);
    fs.accessSync(there, fs.constants.W_OK);
    return { name, state: 'ok', detail: `kept in ${at} (ASTRA_HISTORY_DIR)` };
  } catch (err: unknown) {
    return { name, state: 'broken', detail: `ASTRA_HISTORY_DIR cannot be written (${err instanceof Error ? err.message : String(err)})`, remedy: 'point ASTRA_HISTORY_DIR at a folder you can write, or unset it' };
  }
}

function configCheck(): DoctorCheck {
  const name = 'astra.json';
  try {
    const file = findConfigFile();
    if (file === undefined) return { name, state: 'ok', detail: 'none above this folder' };
    const { values } = readConfig(file);
    return { name, state: 'ok', detail: `${file} (${Object.keys(values).join(', ') || 'sets nothing'})` };
  } catch (err: unknown) {
    return { name, state: 'broken', detail: err instanceof Error ? err.message : String(err), remedy: (err as { remedy?: string }).remedy ?? 'fix or remove the file' };
  }
}

/** What works on this machine. */
export async function doctorChecks(env: Env = currentEnv()): Promise<DoctorCheck[]> {
  return [await validatorCheck(), previewCheck(getVisualBackendStatus()), historyCheck(), configCheck(), ...assistantChecks(env), ...copyChecks(env)];
}

/** The checks as a person reads them (nothing under --json). */
export function printChecks(out: GlobalOpts, checks: readonly DoctorCheck[]): void {
  print(out, `${CLI_NAME} ${CLI_VERSION} on ${process.platform} ${process.arch}, Node ${process.versions.node}`);
  for (const check of checks) {
    print(out, `${check.state.toUpperCase().padEnd(8)}${check.name}: ${check.detail}`);
    if (check.remedy) print(out, `        ${check.remedy}`);
  }
}

export async function cmdDoctor(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'doctor');
  if (args.length > 0) return usage(out, `doctor takes no arguments (got "${args[0]}")`);
  const checks = await doctorChecks();
  const broken = checks.some((check) => check.state === 'broken');
  printChecks(out, checks);
  printJson(out, { ok: !broken, version: CLI_VERSION, platform: process.platform, arch: process.arch, node: process.versions.node, checks });
  return broken ? EXIT_BROKEN : EXIT_OK;
}
