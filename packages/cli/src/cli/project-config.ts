/**
 * `astra.json`: the defaults of a project for the command line. It is found by walking up from the working folder, and each key is the default of
 * the flag of the same name, so a flag that is given always wins. Only the command line reads it. It never widens what ASTra may read: the files
 * that it names are inside its own folder, and there is no key for more folders.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { TEMPLATE_NAMES } from '@attentionform/astra-engine/internal';
import { closestNames, isFileGuideRef, isMarkdownTemplateRef, isTemplateFileRef } from '@attentionform/astra-engine/internal';

export const CONFIG_NAME = 'astra.json';

/** The keys of astra.json, each with the flag that it is the default of. */
export const CONFIG_KEYS = {
  styleGuide: '--style-guide',
  template: '--template',
  author: '--author',
  pageSize: '--page-size',
  orientation: '--landscape / --portrait',
  margins: '--margins',
} as const;
export type ConfigKey = keyof typeof CONFIG_KEYS;

export interface ProjectConfig {
  /** Where it was read from. */
  file: string;
  /** The values, with the files that they name as absolute paths. */
  values: Partial<Record<ConfigKey, string>>;
}

export class ConfigError extends Error {
  readonly code = 'E_VALIDATION';
  constructor(file: string, problem: string, readonly remedy: string) {
    // Said in words, because paths are cut from error messages.
    const up = path.relative(process.cwd(), file).split(path.sep).filter((part) => part === '..').length;
    super(`${up === 0 ? CONFIG_NAME : `the ${CONFIG_NAME} ${up} folder${up === 1 ? '' : 's'} up`}: ${problem}`);
    this.name = 'ConfigError';
  }
}

/**
 * The astra.json that applies in `from`: the nearest one up to the home folder, which is not read, so that one machine does not hide a setting
 * from every script. A file that another user owns is passed over, because anyone can put one in a shared folder such as /tmp.
 */
export function findConfigFile(from: string = process.cwd(), home: string = os.homedir()): string | undefined {
  const real = (p: string): string => (fs.existsSync(p) ? fs.realpathSync(p) : path.resolve(p));
  const stop = real(home);
  let folder = real(from);
  for (;;) {
    if (folder === stop) return undefined;
    const file = path.join(folder, CONFIG_NAME);
    if (fs.existsSync(file) && (process.getuid === undefined || fs.statSync(file).uid === process.getuid())) return file;
    const parent = path.dirname(folder);
    if (parent === folder) return undefined;
    folder = parent;
  }
}

export function readConfig(file: string): ProjectConfig {
  const keys = Object.keys(CONFIG_KEYS);
  const fail = (problem: string, remedy: string): never => {
    throw new ConfigError(file, problem, remedy);
  };
  if (fs.statSync(file).size > 64_000) fail('is larger than 64 kB', `keep only the keys ${keys.join(', ')}`);
  let parsed: unknown;
  try {
    parsed = JSON.parse(fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, ''));
  } catch (err: unknown) {
    fail(`is not JSON (${err instanceof Error ? err.message : String(err)})`, 'write it as { "styleGuide": "corporate" }');
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) fail('is not an object', 'write it as { "styleGuide": "corporate" }');
  const folder = path.dirname(file);
  const values: ProjectConfig['values'] = {};
  for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
    if (/^allowed.?dirs?$/i.test(key)) fail(`"${key}" is not a key: astra.json never widens what ASTra may read`, 'pass --allowed-dir where it is needed');
    if (!keys.includes(key)) {
      const near = closestNames(key, keys)[0];
      fail(`unknown key "${key}"${near ? `; did you mean "${near}"?` : ''}`, `the keys are ${keys.join(', ')}`);
    }
    if (typeof value !== 'string' || value.trim() === '') fail(`"${key}" must be a text value`, `write it as "${key}": "..."`);
    values[key as ConfigKey] = (value as string).trim();
    if (key === 'author' && (value as string).trim().length > 128) fail('"author" is longer than 128 characters', 'give a shorter name');
  }

  // A file that the config names is read from the folder of the config, and only from inside it.
  const inside = (named: string, key: ConfigKey): string => {
    const at = path.resolve(folder, named);
    const rest = path.relative(folder, fs.existsSync(at) ? fs.realpathSync(at) : at);
    if (rest === '' || rest === '..' || rest.startsWith(`..${path.sep}`) || path.isAbsolute(rest)) {
      fail(`"${key}" names "${named}", which is outside the folder of astra.json`, `keep the file in that folder, or pass ${CONFIG_KEYS[key]} on the command line`);
    }
    if (!fs.existsSync(at)) fail(`"${key}" names "${named}", which is not there`, 'fix the path; it is read from the folder of astra.json');
    return at;
  };
  if (values.styleGuide !== undefined && isFileGuideRef(values.styleGuide)) values.styleGuide = inside(values.styleGuide, 'styleGuide');
  if (values.template !== undefined) {
    if (isTemplateFileRef(values.template) || isMarkdownTemplateRef(values.template)) values.template = inside(values.template, 'template');
    else if (!(TEMPLATE_NAMES as readonly string[]).includes(values.template)) {
      fail(`"template" is "${values.template}", which is not a template`, `use one of ${TEMPLATE_NAMES.join(', ')}, or the path of a Word file`);
    }
  }
  if (values.orientation !== undefined && values.orientation !== 'portrait' && values.orientation !== 'landscape') {
    fail(`"orientation" is "${values.orientation}"`, 'use portrait or landscape');
  }
  return { file, values };
}

export function projectConfig(from?: string): ProjectConfig | undefined {
  const file = findConfigFile(from);
  return file === undefined ? undefined : readConfig(file);
}
