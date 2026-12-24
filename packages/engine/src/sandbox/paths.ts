import os from 'node:os';
/**
 * Q0a central sandbox path jail (single source of truth).
 *
 * Consolidates the 7 pre-existing local copies:
 * - packages/engine/src/document-manager.ts:isPathInsideDir + canonicalizeForSandbox
 * - packages/engine/src/compose/markdown.ts:isPathInsideDir + canonicalizeForAsset
 * - packages/engine/src/recovery.ts:isPathInsideDir
 * - packages/cli/src/export.ts:isPathInsideDir + canonicalizeForAsset
 * - packages/engine/src/tool-layer/lib/session-store.ts:isMcpPathInsideDir + canonicalizeForMcp
 *
 * Semantics are byte-identical to the majority (normalize + win32-aware
 * prefix) implementation. `isPathInsideDir` is lexical only (no I/O);
 * callers canonicalize with `canonicalizeForAsset` first when symlink
 * closure is required. `assertInside` composes both and throws E_SANDBOX
 * with a remedy.
 */
import fs from 'fs';
import fsp from 'fs/promises';
import path from 'path';

/**
 * True when a reference starts with a URI scheme such as `https:`, `data:` or `file:`.
 * A Windows drive letter followed by a slash (`C:\\x`, `C:/x`) is a path, not a scheme. A bare
 * `C:` or `C:name` (a path relative to the working folder of a drive) still counts as a scheme,
 * so it is refused like any other reference that does not name a file inside the jail.
 */
export function hasUriScheme(ref: string): boolean {
  if (/^[a-zA-Z]:[\\/]/.test(ref)) return false;
  return /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(ref);
}

/**
 * Removes the separators at the end of a normalized path, but keeps a root such as `/` or `C:\`
 * whole. `path.normalize` keeps a trailing separator, and comparing with `dir + sep` then looks
 * for two of them.
 */
function withoutTrailingSeparator(p: typeof path.posix, normalized: string): string {
  const root = p.parse(normalized).root;
  let out = normalized;
  while (out.length > root.length && out.endsWith(p.sep)) out = out.slice(0, -1);
  return out;
}

/**
 * Lexical containment: true when `candidate` equals `dir` or lives under it.
 * Win32-aware (case-insensitive, accepts `/` and `\\`); POSIX case-sensitive. No filesystem I/O.
 * A folder given with a trailing separator, or a root such as `/` or `C:\`, counts the same as
 * the folder without it. The `platform` argument picks the path rules, so every system can be
 * tested on any machine.
 */
export function isPathInsideDir(
  candidate: string,
  dir: string,
  platform: string = process.platform
): boolean {
  const p = platform === 'win32' ? path.win32 : path.posix;
  let c = withoutTrailingSeparator(p, p.normalize(candidate));
  let d = withoutTrailingSeparator(p, p.normalize(dir));
  if (platform === 'win32') {
    c = c.toLowerCase();
    d = d.toLowerCase();
  }
  if (c === d) return true;
  return c.startsWith(d.endsWith(p.sep) ? d : d + p.sep);
}

/**
 * Canonicalizes a resolved path for sandbox decisions: resolves symlinks /
 * junctions via realpathSync when the target exists, otherwise realpaths the
 * nearest existing ancestor and re-appends the remainder (save targets that
 * don't exist yet still get their PARENT canonicalized, closing the
 * symlink-parent escape).
 */
export function canonicalizeForAsset(resolved: string): string {
  try {
    return fs.realpathSync(resolved);
  } catch {
    /* not existing — walk up */
  }
  let cur = resolved;
  const stack: string[] = [];
  for (;;) {
    const parent = path.dirname(cur);
    if (parent === cur) return resolved; // filesystem root reached
    stack.unshift(path.basename(cur));
    cur = parent;
    try {
      return path.join(fs.realpathSync(cur), ...stack);
    } catch {
      /* keep walking up */
    }
  }
}

export interface AssertInsideOptions {
  /** Override the human message body (without the E_SANDBOX prefix). */
  message?: string;
  /** Override the remedy attached as `.remedy` and in the message. */
  remedy?: string;
}

/**
 * Canonicalize both sides and throw E_SANDBOX (with `code` + `remedy`) when
 * the candidate escapes `dir`. Returns the canonical candidate on success.
 */
export function assertInside(
  candidate: string,
  dir: string,
  opts?: AssertInsideOptions
): string {
  const canonicalCandidate = canonicalizeForAsset(path.normalize(candidate));
  const canonicalDir = canonicalizeForAsset(path.normalize(dir));
  if (
    !isPathInsideDir(canonicalCandidate, canonicalDir) &&
    canonicalCandidate !== canonicalDir
  ) {
    const remedy =
      opts?.remedy ??
      'Keep the path inside the allowed directory (paths are canonicalized with realpath).';
    const body =
      opts?.message ?? `Path "${candidate}" resolves outside the allowed directory.`;
    throw Object.assign(new Error(`E_SANDBOX: ${body} Remedy: ${remedy}`), {
      code: 'E_SANDBOX',
      remedy,
    });
  }
  return canonicalCandidate;
}

let trustedRootsProvider: (() => readonly string[]) | undefined;

/**
 * Registers the folders a host trusts as roots for writing (the folders the
 * user allowed). The symlink walk of assertWriteTargetNoSymlink stops there.
 * Without a provider the walk goes to the filesystem root as before.
 */
export function setTrustedWriteRootsProvider(provider: (() => readonly string[]) | undefined): void {
  trustedRootsProvider = provider;
}

function currentTrustedRoots(): Set<string> {
  const roots = new Set<string>();
  if (!trustedRootsProvider) return roots;
  try {
    for (const root of trustedRootsProvider()) roots.add(path.resolve(root));
  } catch {
    /* a failing provider trusts nothing */
  }
  return roots;
}

/**
 * M1 dangling-symlink save guard (single source of truth for all file-writing
 * paths: MCP save/export/new-document/history-revert/redo — primary plus
 * failure-restore writes — engine PDF copy-out and git sidecar writes).
 *
 * `canonicalizeForAsset` resolves symlinks via realpath, but a DANGLING
 * symlink (leaf points at a nonexistent target) throws in realpathSync, falls
 * back to the nearest existing ancestor, and validates the PARENT — while a
 * later `writeFile`/`copyFile` follows the link outside the jail. Live-target
 * symlinks are already refused by canonical containment; this closes the
 * nonexistent-target hole specifically.
 *
 * Refuses (E_SANDBOX) when ANY existing path component from the filesystem
 * root down to the leaf is a symlink (lstat, never follows — so dangling
 * links are seen). Missing components (not-yet-created save targets) are
 * skipped; the post-mkdir re-check covers races. Regular files and real dirs
 * pass untouched, so live targets stay writable.
 *
 * The walk ends at a trusted root (see setTrustedWriteRootsProvider): the
 * root itself and everything above it are the user's choice of folder, so a
 * link there (macOS /tmp and /var, a synced or external drive) is not
 * examined. Links below the root are still refused.
 */
export function assertWriteTargetNoSymlink(resolvedTarget: string): void {
  const abs = path.resolve(resolvedTarget);
  const trustedRoots = currentTrustedRoots();
  let cur = abs;
  for (;;) {
    if (trustedRoots.has(cur)) return;
    let st: fs.Stats;
    try {
      st = fs.lstatSync(cur);
    } catch {
      /* missing component — nothing to refuse yet */
      const parent = path.dirname(cur);
      if (parent === cur) return;
      cur = parent;
      continue;
    }
    if (st.isSymbolicLink()) {
      const remedy =
        'Remove the symlink at the output path and write inside the allowed directory (paths are canonicalized with realpath).';
      throw Object.assign(
        new Error(`E_SANDBOX: output path "${path.basename(abs)}" traverses a symlink at "${cur}" and was refused. Remedy: ${remedy}`),
        { code: 'E_SANDBOX', remedy }
      );
    }
    const parent = path.dirname(cur);
    if (parent === cur) return;
    cur = parent;
  }
}

/**
 * O_NOFOLLOW hardened file write (closes the lstat→write TOCTOU window).
 * Pre-checks `assertWriteTargetNoSymlink`, then opens with
 * `O_WRONLY|O_CREAT|O_TRUNC|O_NOFOLLOW` so a symlink swapped in between the
 * check and the open fails with ELOOP (mapped to E_SANDBOX) instead of
 * following outside the jail. fsyncs before close. Post-write lstat refuses
 * a symlink planted at the destination during the write.
 */
export async function writeFileNoFollow(
  target: string,
  data: Buffer | string,
  encoding: BufferEncoding = 'utf8'
): Promise<void> {
  assertWriteTargetNoSymlink(path.resolve(target));
  const flags =
    fs.constants.O_WRONLY | fs.constants.O_CREAT | fs.constants.O_TRUNC | fs.constants.O_NOFOLLOW;
  let fh: fsp.FileHandle | undefined;
  try {
    fh = await fsp.open(target, flags, 0o600);
  } catch (err: unknown) {
    if ((err as { code?: string } | undefined)?.code === 'ELOOP') {
      const remedy =
        'Remove the symlink at the output path and write inside the allowed directory (paths are canonicalized with realpath).';
      throw Object.assign(
        new Error(`E_SANDBOX: output path "${path.basename(target)}" is a symlink and was refused. Remedy: ${remedy}`),
        { code: 'E_SANDBOX', remedy }
      );
    }
    throw err;
  }
  try {
    if (typeof data === 'string') await fh.writeFile(data, encoding);
    else await fh.writeFile(data);
    await fh.sync();
  } finally {
    try {
      await fh.close();
    } catch {
      /* close must never mask the write verdict */
    }
  }
  assertWriteTargetNoSymlink(path.resolve(target));
}

/** Sync variant of `writeFileNoFollow` (engine PDF copy-out path). */
export function writeFileNoFollowSync(
  target: string,
  data: Buffer | string,
  encoding: BufferEncoding = 'utf8'
): void {
  assertWriteTargetNoSymlink(path.resolve(target));
  const flags =
    fs.constants.O_WRONLY | fs.constants.O_CREAT | fs.constants.O_TRUNC | fs.constants.O_NOFOLLOW;
  let fd: number | undefined;
  try {
    fd = fs.openSync(target, flags, 0o600);
  } catch (err: unknown) {
    if ((err as { code?: string } | undefined)?.code === 'ELOOP') {
      const remedy =
        'Remove the symlink at the output path and write inside the allowed directory (paths are canonicalized with realpath).';
      throw Object.assign(
        new Error(`E_SANDBOX: output path "${path.basename(target)}" is a symlink and was refused. Remedy: ${remedy}`),
        { code: 'E_SANDBOX', remedy }
      );
    }
    throw err;
  }
  try {
    if (typeof data === 'string') fs.writeFileSync(fd, data, encoding);
    else fs.writeFileSync(fd, data);
    fs.fsyncSync(fd);
  } finally {
    try {
      if (fd !== undefined) fs.closeSync(fd);
    } catch {
      /* close must never mask the write verdict */
    }
  }
  assertWriteTargetNoSymlink(path.resolve(target));
}

/** `~` and `~/…` (on Windows `~\…` too) name the home folder, as in a shell; any other path is returned as it is. */
export function expandHomePath(value: string): string {
  if (value !== '~' && !value.startsWith('~/') && !(process.platform === 'win32' && value.startsWith('~\\'))) return value;
  // Joined as text: a ".." after the ~ must still be there for the checks that refuse it.
  return `${os.homedir()}${value.slice(1)}`;
}

/**
 * Where the punctuation of a sentence starts at the end of a text. Counted by hand: a pattern anchored only at the end takes a time that
 * grows with the square of a long run of dots.
 */
export function sentenceEnd(text: string): number {
  let i = text.length;
  while (i > 0 && '.,;:'.includes(text[i - 1]!)) i--;
  return i;
}

/** The home folder, without the separator that HOME may be set with at its end. */
const homeFolder = (): string => os.homedir().replace(/(?<=[^\\/:])[\\/]+$/, '');

/** The path as the file system spells it (long names on Windows, links followed), as far as it exists. */
function realName(value: string): string {
  let head = value;
  const tail: string[] = [];
  for (;;) {
    try {
      return path.join(fs.realpathSync.native(head), ...tail);
    } catch {
      const up = path.dirname(head);
      if (up === head) return value;
      tail.unshift(path.basename(head));
      head = up;
    }
  }
}

/** A path in the home folder written from `~`, so that it can be shown without the account name; any other path is returned as it is. */
export function abbreviateHome(value: string): string {
  const home = homeFolder();
  if (home.length <= path.parse(home).root.length) return value;
  const shape = (text: string): string => (process.platform === 'win32' ? text.replace(/\//g, '\\').toLowerCase() : text);
  const from = (text: string, folder: string): string | undefined => {
    const rest = text.slice(folder.length);
    // What follows the folder is a separator or the punctuation of a sentence, so that /home/ann is not found in /home/anna.
    return shape(text).startsWith(shape(folder)) && (/^[\\/]/.test(rest) || sentenceEnd(rest) === 0) ? `~${rest}` : undefined;
  };
  const end = value.slice(sentenceEnd(value));
  const real = (): string | undefined => {
    if (!path.isAbsolute(value)) return undefined;
    const found = from(realName(value.slice(0, value.length - end.length)), realName(home));
    return found === undefined ? undefined : found + end;
  };
  return from(value, home) ?? real() ?? value;
}

/**
 * Text for a caller that must not learn where files live on the host (an AI agent, a client of a shared server):
 * every absolute path is replaced with `[redacted-path]`. POSIX homes, temp and system folders, macOS
 * `/private` and `/Users`, Windows drive letters, UNC shares and paths from `~` are covered; a relative path is
 * kept. `keep` may spare a path the caller already knows (one inside the folders it works in); a spared path in
 * the home folder is written from `~`.
 *
 * A folder name may hold spaces. `known` names folders that are hidden whole whatever they are called (the home
 * and temporary folders always are); elsewhere a space belongs to the path when a separator follows within a few
 * words, so that no part of a name such as `John Smith` stays behind.
 */
export function redactHostPaths(raw: string, keep?: (path: string) => boolean, known: readonly string[] = []): string {
  let text = String(raw ?? '');
  const kept: string[] = [];
  // A kept path is set aside, so that no later pattern cuts into it. The punctuation of the sentence stays where it is.
  const redact = (match: string): string => {
    const cut = sentenceEnd(match);
    const found = match.slice(0, cut);
    const tail = match.slice(cut);
    return (keep?.(expandHomePath(found)) ? `\uE000${kept.push(abbreviateHome(found)) - 1}\uE000` : '[redacted-path]') + tail;
  };
  const end = '"\'`()\\[\\]\\uE000';
  const name = `[^\\s\\\\/,:;${end}]+`;
  // One more character of a path: any but a space or a delimiter, a space inside a folder name, or a part in brackets that a separator follows.
  const step = `(?:[^\\s${end}]|(?<!\\.[A-Za-z0-9]{2,5}) (?=${name}(?: ${name}){0,2}[\\\\/][^\\s${end}])| ?\\([^()\\n]{0,80}\\)(?=[^\\s()"'\`]{0,80}[\\\\/]))`;
  const windows = process.platform === 'win32';
  const escape = (value: string): string => {
    const literal = value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return windows ? literal.replace(/\\\\|\//g, '[\\\\/]') : literal;
  };
  // What follows a known folder when the name goes on, so that it names another folder: `work.bak`, or a longer name with spaces or
  // brackets up to its separator. A space before a separator, or before `~` or a drive letter, starts another path and not a longer name.
  const onward = `[^"'\`\\n\\\\/~:]{0,200}`;
  const longer = `(?=[^\\s\\\\/.,;:${end}]|[.,;:]{1,8}[^\\s.,;:${end}]| ${onward}(?<!\\s)[\\\\/]| ?\\([^()\\n]{0,80}\\)[\\\\/])(?:${onward}(?<!\\s)(?=[\\\\/]))?${step}*`;
  // A web address is not a path of this computer.
  text = text.replace(/\bhttps?:\/\/[A-Za-z0-9.-]+(?::\d+)?(?:\/[A-Za-z0-9._~%!$&*+=:@/?#-]*)?/g, (url) => `\uE000${kept.push(url) - 1}\uE000`);
  const folders = [...new Set([...known, ...known.map(abbreviateHome), homeFolder(), os.tmpdir()])].filter((folder) => folder.length > 3).sort((a, b) => b.length - a.length);
  for (const folder of folders) {
    // Not in the middle of a relative path.
    text = text.replace(new RegExp(`(?<![\\w.~-])${escape(folder)}(?:[\\\\/]${step}*|${longer})?`, windows ? 'gi' : 'g'), redact);
  }
  // A path from ~ goes first, so that no later pattern takes its middle out of it.
  text = text.replace(new RegExp(`(?<![\\w.~-])~(?=[\\\\/])${step}*`, 'g'), redact);
  const under = (prefix: string): RegExp => new RegExp(`${prefix}${step}*`, 'g');
  // Drive letters and shares before the folder names below, which would otherwise take the middle out of C:/Users/….
  text = text.replace(under('(?<![A-Za-z])[A-Za-z]:(?:\\\\|/(?!/))'), redact);
  text = text.replace(under('\\\\\\\\'), redact);
  // Longest bases first, so /private/tmp/… is one unit.
  for (const base of ['private', 'home', 'tmp', 'var', 'Users']) text = text.replace(under(`\\/${base}\\/`), redact);
  // A system folder counts only as a whole name (/data, /data/x), never as the start of a word (/database).
  text = text.replace(new RegExp(`\\/(?:root|etc|opt|usr|srv|mnt|media|data|workspace|app)(?=[/\\s${end}]|$)(?:\\/${step}*)?`, 'g'), redact);
  return text.replace(/\uE000(\d+)\uE000/g, (_all, index: string) => kept[Number(index)]!);
}
