/**
 * Named + file style guide resolution.
 *
 * A guide ref is either a file path (`./brand.md`, `/workspace/g.md`) or a
 * bundled name (`corporate`) that resolves under `BUNDLED_GUIDE_DIR`
 * (`packages/engine/templates/guides/<name>.md`, pinned by the parser
 * module). Bundled markdown files themselves ship separately — until they
 * do, named resolution fails cleanly with a coded error, never silently.
 *
 * Jail rule (mirrors image ingestion): relative file refs resolve under
 * `allowedDir` when one is configured, else the process working directory;
 * an absolute ref alongside `allowedDir` must sit inside it. Remote URLs
 * fail closed. Parse diagnostics ride along — a resolved guide still
 * builds documents when it parsed with warnings.
 */
import { folderRemedy } from '../sandbox/extra-roots';
import fs from 'fs';
import path from 'path';
import {
  bundledGuidePath,
  isFileGuideRef,
  parseStyleGuide,
} from './parser';
import type { StyleGuideConfig } from './types';
import { createDefaultStyleGuide } from './defaults';
import { canonicalizeForAsset, hasUriScheme, isPathInsideDir, expandHomePath } from '../sandbox/paths';
import { toError } from '../errors';
import { readImageFileBytes } from '../operations/image-file';
import { decodeImageBytes } from '../operations/image-file';
import { closestNames } from '../closest-names';
import { BUNDLED_GUIDE_SOURCES } from './bundled-guides.generated';

/**
 * Options for `resolveStyleGuide`. `allowedDir` is the folder that file paths are resolved in.
 */
export interface ResolveStyleGuideOptions {
  /** The folder that a relative file path is resolved in. Without it, a relative path is resolved from the current directory. */
  allowedDir?: string;
}

/**
 * A style guide that was found and read: its `config`, the `warnings` from reading it, and the absolute `filePath` that it came from.
 */
export interface ResolvedStyleGuide {
  config: StyleGuideConfig;
  /** Parser diagnostics for the resolved file: real problems only (a bad value, an unknown key, a hex fix). */
  warnings: string[];
  /** The sections the guide leaves out, which the built-in defaults fill. Not a problem, so not in `warnings`. */
  defaultsUsed: string[];
  /** Canonical absolute path of the file the guide was read from. */
  filePath: string;
}

function hasScheme(ref: string): boolean {
  return hasUriScheme(ref);
}

function failValidation(message: string, remedy: string): never {
  throw toError('E_VALIDATION', message, remedy);
}

/** The names of the built-in guide that every document gets when it is given none (`DEFAULT_STYLE_GUIDE`). `Default Corporate`, its old name, is still accepted. */
export const BUILT_IN_GUIDE_NAMES = ['default', 'Default Corporate'] as const;

/** Shown as the `filePath` of the built-in guide, which is not read from a file. */
export const BUILT_IN_GUIDE_PATH = '(built-in: default)';

const isBuiltInGuideName = (ref: string): boolean => {
  const key = ref.trim().toLowerCase().replace(/[\s_-]+/g, ' ');
  return key === 'default' || key === 'default corporate';
};

/** Absolute path candidates for a bundled guide name, first hit wins. */
export function bundledGuideCandidates(name: string): string[] {
  const rel = bundledGuidePath(name);
  const base = `${rel.split('/').pop()}`;
  const out = [
    path.resolve(process.cwd(), rel),
    path.join(__dirname, '..', 'templates', 'guides', base),
    path.join(__dirname, '..', '..', 'templates', 'guides', base),
    path.join(__dirname, 'templates', 'guides', base),
  ];
  const installed = installedEngineGuide(base);
  if (installed) out.push(installed);
  return out;
}

/**
 * Locates the guide inside an installed engine copy for bundled callers
 * whose own folder is not the engine folder. Walks up from this module
 * looking for a sibling engine install holding the shipped copy.
 */
function installedEngineGuide(base: string): string | undefined {
  const dir = installedEngineDir();
  if (!dir) return undefined;
  return path.join(dir, base);
}

function installedEngineDir(): string | undefined {
  try {
    let dir = __dirname;
    for (let i = 0; i < 6; i++) {
      const cand = path.join(
        dir,
        'node_modules',
        '@attentionform',
        'astra-engine',
        'dist',
        'templates',
        'guides',
      );
      if (fs.existsSync(cand)) return cand;
      const parent = path.dirname(dir);
      if (parent === dir) break;
      dir = parent;
    }
  } catch {
    /* best-effort only */
  }
  return undefined;
}

/** The names of the style guides that ship with the engine: `corporate`, `default`, `legal` and `technical`. A name goes to `resolveStyleGuide`. */
export function listBundledGuides(): string[] {
  const out = new Set<string>(Object.keys(BUNDLED_GUIDE_SOURCES));
  const dirs = [
    path.resolve(process.cwd(), 'packages/engine/templates/guides'),
    path.join(__dirname, '..', 'templates', 'guides'),
    path.join(__dirname, '..', '..', 'templates', 'guides'),
    path.join(__dirname, 'templates', 'guides'),
  ];
  const installedDir = installedEngineDir();
  if (installedDir) dirs.push(installedDir);
  for (const candidate of dirs) {
    try {
      if (!fs.existsSync(candidate)) continue;
      for (const entry of fs.readdirSync(candidate)) {
        if (entry.toLowerCase().endsWith('.md')) {
          out.add(entry.replace(/\.md$/i, ''));
        }
      }
    } catch {
      /* best-effort listing */
    }
  }
  out.add('default');
  return [...out].sort();
}

/** Where an embedded guide says it came from: it is not read from a file. */
const embeddedGuidePath = (name: string): string => `(bundled) templates/guides/${name}.md`;

function resolveBundledGuide(name: string): ResolvedStyleGuide {
  const trimmed = String(name ?? '').trim();
  // The bundled guides are part of the program, so a binary with no files beside it finds them too.
  const embedded = BUNDLED_GUIDE_SOURCES[trimmed.toLowerCase().replace(/\.md$/, '')];
  if (embedded !== undefined) {
    const { config, warnings, defaultsUsed } = parseStyleGuide(embedded);
    return { config, warnings, defaultsUsed, filePath: embeddedGuidePath(trimmed.toLowerCase().replace(/\.md$/, '')) };
  }
  for (const candidate of bundledGuideCandidates(trimmed)) {
    try {
      if (!fs.existsSync(candidate)) continue;
      const markdown = fs.readFileSync(candidate, 'utf8');
      const { config, warnings, defaultsUsed } = parseStyleGuide(markdown);
      return { config, warnings, defaultsUsed, filePath: canonicalizeForAsset(candidate) };
    } catch (err) {
      if (err instanceof Error && /E_VALIDATION|E_SANDBOX|E_IO/.test(err.message)) {
        throw err;
      }
      failValidation(
        `style guide '${trimmed}' is not readable (${err instanceof Error ? err.message : String(err)})`,
        `check file permissions for the bundled guide, or pass a file path to a style-guide.md instead`,
      );
    }
  }
  const available = listBundledGuides();
  const renamed = trimmed.toLowerCase() === 'report' ? ` ('report' is now 'corporate')` : '';
  const near = closestNames(trimmed, available)[0];
  const guess = near && !renamed ? `; did you mean '${near}'?` : '';
  failValidation(
    `unknown style guide '${trimmed}': no bundled guide found${renamed} (available: ${available.join(', ')})${guess}`,
    `pass one of: ${available.join(', ')} ("default" is the built-in guide that a document gets when it is given none), or a file path to a style-guide.md`,
  );
}

/**
 * Reads the logo file of a guide: the file lies in the folder of the guide (a name that leaves it is refused), and it is a picture that Word can show.
 * A logo that cannot be used is dropped with a note, and the guide still works without it.
 */
function readLogo(config: StyleGuideConfig, folder: string, warnings: string[]): void {
  const brand = config.brand;
  if (brand?.logo === undefined) return;
  try {
    const bytes = readImageFileBytes(brand.logo, folder);
    decodeImageBytes(bytes, 'use a real png, jpg, gif, webp, bmp, tiff or svg picture');
    brand.logoData = bytes.toString('base64');
  } catch (err) {
    delete brand.logo;
    config.explicit = (config.explicit ?? []).filter((key) => key !== 'brand.logo');
    warnings.push(`Logo is not used: ${(err as Error).message.replace(/^E_[A-Z]+: /, '')}`);
  }
}

function resolveFileGuide(ref: string, opts?: ResolveStyleGuideOptions): ResolvedStyleGuide {
  const trimmed = expandHomePath(String(ref ?? '').trim());
  if (hasScheme(trimmed)) {
    failValidation(
      `style guide '${trimmed}' is a remote URL; guides must be local files or bundled names`,
      'download the guide markdown into the workspace and pass its file path instead',
    );
  }
  const allowed = opts?.allowedDir?.trim() ? expandHomePath(opts.allowedDir.trim()) : undefined;
  const base = allowed ?? process.cwd();
  const candidate = path.isAbsolute(trimmed)
    ? path.resolve(trimmed)
    : path.resolve(base, trimmed);
  if (allowed) {
    const canonicalAllowed = canonicalizeForAsset(path.resolve(allowed));
    const canonicalCandidate = canonicalizeForAsset(candidate);
    if (
      !isPathInsideDir(canonicalCandidate, canonicalAllowed) &&
      canonicalCandidate !== canonicalAllowed
    ) {
      throw toError(
        'E_SANDBOX',
        `style guide '${trimmed}' resolves outside the allowed directory`,
        folderRemedy(`keep guide files inside the allowed directory (${canonicalAllowed}) and use a relative path. The command line takes another folder with --allowed-dir <dir>; an MCP client grants a folder as a root`),
      );
    }
  }
  let markdown: string;
  try {
    markdown = fs.readFileSync(candidate, 'utf8');
  } catch {
    failValidation(
      `style guide file '${trimmed}' not found (resolved '${candidate}')`,
      'pass a readable .md file path, or a bundled guide name',
    );
  }
  const { config, warnings, defaultsUsed } = parseStyleGuide(markdown);
  readLogo(config, path.dirname(candidate), warnings);
  return { config, warnings, defaultsUsed, filePath: canonicalizeForAsset(candidate) };
}

/**
 * Finds a style guide from a name or a path and reads it. A value that ends in `.md`, or holds a path separator, is a file and is read from disk inside the allowed folder.
 * Any other value is the name of a bundled guide. An unknown name or a missing file throws `E_VALIDATION`. It never falls back to defaults.
 */
export function resolveStyleGuide(
  ref: string,
  opts?: ResolveStyleGuideOptions,
): ResolvedStyleGuide {
  if (typeof ref !== 'string' || ref.trim() === '') {
    failValidation(
      'style guide ref must be a non-empty string',
      'pass a bundled guide name or a file path to a style-guide.md',
    );
  }
  const trimmed = ref.trim();
  if (hasScheme(trimmed) || isFileGuideRef(trimmed)) {
    return resolveFileGuide(trimmed, opts);
  }
  // The guide that a document gets when none is given can also be asked for by name.
  if (isBuiltInGuideName(trimmed)) {
    const config = createDefaultStyleGuide();
    // Asked for by name it must give what giving no guide gives: alerts and callouts keep their own colours, so it names no single theme.
    delete config.callouts?.defaultTheme;
    return { config, warnings: [], defaultsUsed: [], filePath: BUILT_IN_GUIDE_PATH };
  }
  return resolveBundledGuide(trimmed);
}
