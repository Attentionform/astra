import { captureOriginal, getOriginalInfo, originalSha256 } from './original';
import fs from 'fs';
import os from 'os';
import type { Dirent } from 'fs';
import fsp from 'fs/promises';
import path from 'path';
import crypto from 'crypto';
import git from 'isomorphic-git';
import { assertWriteTargetNoSymlink, writeFileNoFollow } from './sandbox/paths';
import { toError } from './errors';

/**
 * The name of the environment variable `ASTRA_HISTORY_DIR`. Set it to a folder to keep the history of every document there. When it is unset or empty,
 * each document keeps its history in a `.astra` folder beside it.
 */
export const HISTORY_DIR_ENV = 'ASTRA_HISTORY_DIR';

function historyRoot(): string | null {
  const raw = process.env[HISTORY_DIR_ENV];
  return typeof raw === 'string' && raw.trim() !== '' ? path.resolve(raw.trim()) : null;
}

/**
 * Folder name under the history root for one document directory (two folders can hold the same file name).
 * Keyed on the real folder, so reaching it through a symlink finds the same history.
 */
function historyKey(docDir: string): string {
  let dir = path.resolve(docDir);
  try {
    dir = fs.realpathSync(dir);
  } catch {
    /* the folder does not exist yet: key on the path as given */
  }
  return crypto.createHash('sha256').update(dir).digest('hex').slice(0, 16);
}

/** Everything the history root holds sits under `<root>/<16 hex characters>/`; a document elsewhere under the root is just a document. */
const HISTORY_SIDECAR_REL = /^[0-9a-f]{16}[\\/]/;

/** True when `target` is a sidecar repository directory rather than a document path. */
function isRepoDirTarget(target: string): boolean {
  const normalized = target.replace(/\\/g, '/');
  if (normalized.includes('/.astra/') || path.basename(target) === '.astra') return true;
  const root = historyRoot();
  if (root === null) return false;
  const resolved = path.resolve(target);
  if (!HISTORY_SIDECAR_REL.test(path.relative(root, resolved))) return false;
  // A document that happens to sit at such a path is still a document.
  try {
    return !fs.statSync(resolved).isFile();
  } catch {
    return true;
  }
}

/**
 * The folder that holds the history of a document: `.astra/<file name>` beside the document, or a folder under `ASTRA_HISTORY_DIR` when that is set.
 */
export function getRepoDir(docPath: string): string {
  // e.g. /home/user/thesis.astra.docx -> /home/user/.astra/thesis.astra.docx/
  // With ASTRA_HISTORY_DIR=/h: /h/<16-hex key of /home/user>/thesis.astra.docx/
  const root = historyRoot();
  if (root !== null) return path.join(root, historyKey(path.dirname(docPath)), path.basename(docPath));
  return path.join(path.dirname(docPath), '.astra', path.basename(docPath));
}

/**
 * Snapshot-format marker. A commit written by 0.4.2 or later carries this file in its git tree ONLY
 * when the code proved that the commit records EVERY package part of the snapshot it was given
 * (see isTrackedPackageFile) and holds no stale part. A commit without a valid marker was written by
 * an older ASTra version, or could not be proven complete, so its completeness is unknown and a
 * restore from it uses the legacy set (isLegacyTrackedPackageFile). The marker is a history file,
 * never a package part.
 */
export const SNAPSHOT_FORMAT_MARKER = '.astra-snapshot-format';
/** Content of the marker file; bump when the snapshot format changes again. */
export const SNAPSHOT_FORMAT_VERSION = '2';

/** True when marker file content names exactly the snapshot format this build understands. */
export function isCompleteSnapshotMarker(content: Buffer | Uint8Array | string | undefined): boolean {
  if (content === undefined) return false;
  return Buffer.from(content as Buffer).toString('utf8').trim() === SNAPSHOT_FORMAT_VERSION;
}

/** Directory in the history repo that holds package parts whose own names git cannot hold. */
const ESCAPED_DIR = '__astra_escaped__';
/** Longest escaped file name git file systems allow (base64url of the entry name must fit). */
const ESCAPED_NAME_MAX = 255;

/**
 * True when a package entry name cannot be stored as a file of the same name in the history repo: a
 * segment that git treats as its own (".git", ".gitignore", ".gitattributes", ".gitmodules", ...),
 * the snapshot marker, the root-level "document.xml" that the history repo reserves for
 * word/document.xml, or a name inside the escape directory. Such parts are stored escaped.
 */
export function needsHistoryEscape(entryName: string): boolean {
  const name = entryName.replace(/\\/g, '/');
  if (name === SNAPSHOT_FORMAT_MARKER || name === 'document.xml') return true;
  if (name === ESCAPED_DIR || name.startsWith(`${ESCAPED_DIR}/`)) return true;
  return name.split('/').some((segment) => segment.toLowerCase().startsWith('.git'));
}

/** True when the name can never be recorded: empty, a directory entry, absolute, a drive, or climbing out. */
function isUnrecordableName(entryName: string): boolean {
  const name = entryName.replace(/\\/g, '/');
  if (name === '' || name.endsWith('/') || name.startsWith('/') || /^[a-zA-Z]:/.test(name)) return true;
  return name.split('/').some((segment) => segment === '' || segment === '.' || segment === '..');
}

/**
 * Package parts beyond document.xml that history versions so every revert restores them. Since the
 * snapshot-format marker (0.4.2) this is EVERY part except word/document.xml (committed separately)
 * and entries that carry no content or can never be recorded (directory entries, empty, absolute or
 * climbing names; the save path already drops those). Names git cannot hold are stored escaped, not
 * skipped. A whitelist of known names missed the comment-metadata parts and let author names
 * survive a revert.
 */
export function isTrackedPackageFile(entryName: string): boolean {
  const name = entryName.replace(/\\/g, '/');
  if (name === 'word/document.xml') return false;
  return !isUnrecordableName(name);
}

/** Path inside the history repo where a package entry is stored. */
export function historyPathFor(entryName: string): string {
  const name = entryName.replace(/\\/g, '/');
  if (!needsHistoryEscape(name)) return name;
  const encoded = Buffer.from(name, 'utf8').toString('base64url');
  if (encoded.length > ESCAPED_NAME_MAX) {
    throw Object.assign(
      new Error(`E_VALIDATION: the package entry name is too long to record in history (${name.length} characters).`),
      {
        code: 'E_VALIDATION',
        remedy: 'Rename or remove that package part (for example with sanitize_document), then save again.',
      }
    );
  }
  return `${ESCAPED_DIR}/${encoded}`;
}

/** Package entry name for a path stored in the history repo (inverse of historyPathFor). */
export function entryNameFor(repoPath: string): string {
  const rel = repoPath.replace(/\\/g, '/');
  if (!rel.startsWith(`${ESCAPED_DIR}/`)) return rel;
  return Buffer.from(rel.slice(ESCAPED_DIR.length + 1), 'base64url').toString('utf8');
}

/** True for a repo path that holds a package part (everything except document.xml and the marker). */
function isRepoPartPath(repoPath: string): boolean {
  const rel = repoPath.replace(/\\/g, '/');
  return rel !== 'document.xml' && rel !== SNAPSHOT_FORMAT_MARKER && rel !== '' && !rel.startsWith('.git/');
}

/**
 * The set that commits recorded before the snapshot-format marker (0.4.1 and older) versioned.
 * Used only to restore from such a commit: parts outside this set were never recorded there, so a
 * revert must neither delete nor restore them.
 */
export function isLegacyTrackedPackageFile(entryName: string): boolean {
  const name = entryName.replace(/\\/g, '/');
  if (name === 'word/document.xml') return false;
  if (name === 'word/styles.xml') return true;
  if (/^word\/_rels\/(document|header[^/]*|footer[^/]*)\.xml\.rels$/.test(name)) return true;
  if (name === '[Content_Types].xml') return true;
  if (name === 'word/numbering.xml') return true;
  if (name === 'word/comments.xml') return true;
  if (name === 'word/footnotes.xml') return true;
  if (name === 'word/endnotes.xml') return true;
  if (name === 'word/settings.xml') return true;
  if (name.startsWith('word/media/')) return true;
  if (name.startsWith('word/charts/')) return true;
  if (name.startsWith('word/embeddings/')) return true;
  if (name.startsWith('word/theme/')) return true;
  if (/^word\/header[^/]*\.xml$/.test(name)) return true;
  if (/^word\/footer[^/]*\.xml$/.test(name)) return true;
  return false;
}

function toRepoRelative(entryName: string): string {
  return entryName.replace(/\\/g, '/');
}

async function writeAndAdd(
  repoDir: string,
  relPath: string,
  content: string | Buffer
): Promise<void> {
  await git.add({ fs, dir: repoDir, filepath: await writeInRepo(repoDir, relPath, content) });
}

/** Writes one file into the history repo, behind the path guards, and returns its repo path. */
async function writeInRepo(
  repoDir: string,
  relPath: string,
  content: string | Buffer
): Promise<string> {
  const safeRel = toRepoRelative(relPath);
  // Block path traversal out of the repo dir.
  if (isTraversalName(safeRel)) {
    throw new Error(`Security Violation: refusing to track package path '${relPath}'`);
  }
  const fullPath = path.join(repoDir, safeRel);
  const dirName = path.dirname(fullPath);
  // M1: refuse symlink-planted sidecar targets (same guard as the MCP
  // save/export/new-document/history paths: lstat the chain before mkdir so
  // mkdir -p cannot build through a symlink parent, re-check before the
  // O_NOFOLLOW write to close the race window). Refusals throw E_SANDBOX
  // with a remedy and leave history untouched.
  assertWriteTargetNoSymlink(fullPath);
  await fsp.mkdir(dirName, { recursive: true, mode: 0o700 });
  // mkdir mode only applies to newly created dirs: chmod the whole chain
  // (POSIX only) so pre-existing 0755 subdirs also land on 0700.
  await secureDirChain0700(repoDir, dirName);
  assertWriteTargetNoSymlink(fullPath);
  await writeFileNoFollow(fullPath, content);
  return safeRel;
}

/** How many files one `git add` takes: every call rewrites the index, and every file of a call is open at once. */
const ADD_AT_ONCE = 100;

/**
 * Names that must fail loudly (path traversal) instead of being skipped: a ".." path segment, an
 * absolute path or a drive. A name that merely contains two dots ("item..1.xml") is an ordinary name.
 */
function isTraversalName(entryName: string): boolean {
  const name = toRepoRelative(entryName);
  return name.split('/').includes('..') || path.isAbsolute(name) || /^[a-zA-Z]:/.test(name);
}

/**
 * Writes the package parts of one snapshot into the history repo and returns the repo paths written.
 * Parts carrying no content (directory entries) are not recorded; names git cannot hold are stored
 * escaped; traversal names still throw.
 */
async function writeSnapshotParts(
  repoDir: string,
  extraFiles?: Record<string, string | Buffer>
): Promise<Set<string>> {
  const written = new Set<string>();
  if (!extraFiles) return written;
  // Every name is judged before the first file is written.
  for (const [name, content] of Object.entries(extraFiles)) {
    if (isTraversalName(name)) await writeInRepo(repoDir, name, content as string | Buffer); // throws the Security Violation
  }
  for (const [name, content] of Object.entries(extraFiles)) {
    if (!isTrackedPackageFile(name)) continue;
    const repoPath = historyPathFor(name);
    await writeInRepo(repoDir, repoPath, content as string | Buffer);
    written.add(repoPath);
  }
  const paths = [...written];
  for (let at = 0; at < paths.length; at += ADD_AT_ONCE) {
    await git.add({ fs, dir: repoDir, filepath: paths.slice(at, at + ADD_AT_ONCE) });
  }
  return written;
}

/** Repo paths of every package part the index holds (document.xml and the marker excluded). */
async function indexedPartPaths(repoDir: string): Promise<Set<string>> {
  const tracked: string[] = await git.listFiles({ fs, dir: repoDir });
  return new Set(tracked.map((t) => toRepoRelative(t)).filter(isRepoPartPath));
}

/**
 * A failed first initialization can leave package parts staged in a repository
 * with no commits. The explicit `history --init` repair starts a new baseline,
 * so discard those uncommitted package entries before writing the retry's
 * snapshot; otherwise a stale staged part can leak into that baseline.
 */
async function clearUncommittedPackageParts(repoDir: string): Promise<void> {
  const repoRoot = path.resolve(repoDir);
  for (const rel of await indexedPartPaths(repoDir)) {
    if (isTraversalName(rel)) {
      throw Object.assign(new Error(`History repair refused an unsafe indexed path: ${rel}`), { code: 'E_SANDBOX' });
    }
    const fullPath = path.resolve(repoRoot, rel);
    const relative = path.relative(repoRoot, fullPath);
    if (relative === '' || relative === '..' || relative.startsWith(`..${path.sep}`) || path.isAbsolute(relative)) {
      throw Object.assign(new Error(`History repair refused an indexed path outside its repository: ${rel}`), { code: 'E_SANDBOX' });
    }
    assertWriteTargetNoSymlink(fullPath);
    try {
      await fsp.unlink(fullPath);
    } catch (error) {
      if ((error as NodeJS.ErrnoException)?.code !== 'ENOENT') throw error;
    }
    await git.remove({ fs, dir: repoDir, filepath: rel });
  }
}

/** The only expected `git.log` failure that means "no commits yet". */
async function isUnbornHistory(repoDir: string): Promise<boolean> {
  let head: string;
  try {
    head = await fsp.readFile(path.join(repoDir, '.git', 'HEAD'), 'utf8');
  } catch {
    return false;
  }
  if (!/^ref:\s*refs\/heads\/[^\s]+\s*$/.test(head)) return false;
  const [branches, tags] = await Promise.all([
    git.listBranches({ fs, dir: repoDir }),
    git.listTags({ fs, dir: repoDir }),
  ]);
  return branches.length === 0 && tags.length === 0;
}

/**
 * Decides whether the commit being built is a proven complete snapshot: the caller supplied the full
 * package, and the index now holds exactly the parts that were written, no more and no fewer.
 */
async function snapshotIsProvenComplete(
  repoDir: string,
  extraFiles: Record<string, string | Buffer> | undefined,
  written: Set<string>
): Promise<boolean> {
  if (!extraFiles) return false;
  try {
    const indexed = await indexedPartPaths(repoDir);
    if (indexed.size !== written.size) return false;
    for (const p of written) if (!indexed.has(p)) return false;
    return true;
  } catch {
    return false;
  }
}

/**
 * Marks the commit being built as a complete snapshot, or removes a marker carried over from an earlier
 * commit. A marker must never describe a commit that was not proven complete.
 */
async function applySnapshotMarker(repoDir: string, complete: boolean): Promise<void> {
  if (complete) {
    await writeAndAdd(repoDir, SNAPSHOT_FORMAT_MARKER, `${SNAPSHOT_FORMAT_VERSION}\n`);
    return;
  }
  try {
    await fsp.unlink(path.join(repoDir, SNAPSHOT_FORMAT_MARKER));
  } catch {
    /* already gone */
  }
  try {
    await git.remove({ fs, dir: repoDir, filepath: SNAPSHOT_FORMAT_MARKER });
  } catch {
    /* not tracked */
  }
  const stillIndexed = (await git.listFiles({ fs, dir: repoDir })).some((t) => toRepoRelative(t) === SNAPSHOT_FORMAT_MARKER);
  if (stillIndexed) {
    throw new Error('History commit refused: could not clear the snapshot marker of an earlier commit.');
  }
}

/** POSIX-only 0700 chmod (no-op on Windows, best-effort on chmod-less filesystems). */
async function chmod0700BestEffort(dir: string): Promise<void> {
  if (process.platform === 'win32') return;
  try {
    await fsp.chmod(dir, 0o700);
  } catch {
    /* ignore on filesystems not supporting chmod like exFAT/NFS */
  }
}

/**
 * Chmod every directory from repoDir down to `from` (inclusive) to 0700.
 * Guards both freshly created chains (mkdir mode is masked by umask and
 * skipped for pre-existing dirs) and pre-existing 0755 trees. POSIX only;
 * never throws.
 */
async function secureDirChain0700(repoDir: string, from: string): Promise<void> {
  if (process.platform === 'win32') return;
  try {
    const root = path.resolve(repoDir);
    let cur = path.resolve(from);
    if (cur !== root && !cur.startsWith(root + path.sep)) return;
    const stack: string[] = [];
    for (;;) {
      stack.push(cur);
      if (cur === root) break;
      const parent = path.dirname(cur);
      if (parent === cur) break;
      cur = parent;
    }
    for (const dir of stack) {
      await chmod0700BestEffort(dir);
    }
  } catch {
    /* best-effort — permissions must never fail a commit */
  }
}

/**
 * Best-effort recursive migration of a pre-existing repo tree to 0700 dirs
 * (POSIX only). Fresh mkdir already covers new dirs; this catches trees
 * created before the 0700 policy (0755 default). Skips files by design
 * (only dirs get chmod); symlinked dirs are skipped without following to
 * avoid escape outside the repo (chmod would hit the target); unreadable
 * entries are skipped; never throws.
 * Note: readdir never yields '.'/'..', so no extra name guard is needed.
 */
async function migrateExistingTree0700(repoDir: string): Promise<void> {
  if (process.platform === 'win32') return;
  try {
    const stack: string[] = [repoDir];
    while (stack.length > 0) {
      const dir = stack.pop() as string;
      await chmod0700BestEffort(dir);
      let entries: Dirent[] = [];
      try {
        entries = await fsp.readdir(dir, { withFileTypes: true });
      } catch {
        continue;
      }
      for (const entry of entries) {
        // Skip symlinks without following: a symlink-to-dir must never be
        // entered or chmodded (avoids escape outside the repo).
        if (typeof entry?.isSymbolicLink === 'function' && entry.isSymbolicLink()) continue;
        if (typeof entry?.isDirectory !== 'function' || !entry.isDirectory()) continue;
        stack.push(path.join(dir, entry.name));
      }
    }
  } catch {
    /* best-effort */
  }
}

/**
 * Default author recorded on git commits. Callers may override per commit;
 * blank values fall back here. Single-line, capped by the MCP hygiene layer.
 */
export const DEFAULT_COMMIT_AUTHOR = 'ASTra Agent';

function resolveCommitAuthor(author?: string, fallback: string = DEFAULT_COMMIT_AUTHOR): string {
  const clean = (value: unknown): string => (typeof value === 'string' ? value.replace(/[\r\n]+/g, ' ').trim().slice(0, 100) : '');
  // The one given for this version, else ASTRA_AUTHOR (which --author sets), else the default.
  return clean(author) || clean(process.env['ASTRA_AUTHOR']) || fallback;
}

/** The author of a session when somebody chose one: "ASTra" is what a session has when nobody did. */
export const chosenAuthor = (session: string | undefined): string | undefined => (session !== undefined && session.trim() !== '' && session !== 'ASTra' ? session : undefined);

/**
 * History quotas (per document sidecar). High defaults so normal documents
 * (tens of commits, MBs) never hit them; only runaway rapid-save loops do.
 * Configurable via env or per-call limits. Loud E_QUOTA refusal names the
 * raise-the-limit remedy and never silently drops history.
 */
export const HISTORY_MAX_COMMITS_PER_DOC = 1000;
export const HISTORY_MAX_SIDECAR_BYTES = 500 * 1024 * 1024;
/**
 * The name of the environment variable `ASTRA_HISTORY_MAX_COMMITS`: the most versions that the history of one document may hold. The default is 1000 and the largest value is 100000.
 */
export const HISTORY_MAX_COMMITS_ENV = 'ASTRA_HISTORY_MAX_COMMITS';
/**
 * The name of the environment variable `ASTRA_HISTORY_MAX_SIDECAR_BYTES`: the most bytes that the history of one document may take on disk. The default is 500 MB and the largest value is 5 GB.
 */
export const HISTORY_MAX_SIDECAR_BYTES_ENV = 'ASTRA_HISTORY_MAX_SIDECAR_BYTES';
/** L1 upper clamps: env/explicit values above these are capped (env-driven memory/disk exhaustion). */
export const HISTORY_MAX_COMMITS_CLAMP = 100_000;
export const HISTORY_MAX_SIDECAR_BYTES_CLAMP = 5 * 1024 * 1024 * 1024;
/**
 * The error code, `E_QUOTA`, that a save carries when it would take the history over a limit.
 */
export const HISTORY_QUOTA_CODE = 'E_QUOTA' as const;

/**
 * Limits on the history of one document: `maxCommits` is the most versions, and `maxSidecarBytes` is the most bytes on disk. A missing value takes the default or the environment variable.
 */
export interface HistoryQuotaLimits {
  maxCommits?: number;
  maxSidecarBytes?: number;
}

/** Resolves the per-document commit cap (explicit > env > default). Never below 1. L1: clamped to HISTORY_MAX_COMMITS_CLAMP. */
export function resolveHistoryMaxCommits(
  explicit?: number,
  env: NodeJS.ProcessEnv = process.env
): number {
  if (typeof explicit === 'number' && Number.isFinite(explicit) && explicit >= 1) {
    return Math.min(Math.floor(explicit), HISTORY_MAX_COMMITS_CLAMP);
  }
  const raw = (env[HISTORY_MAX_COMMITS_ENV] ?? '').trim();
  const parsed = raw ? Number.parseInt(raw, 10) : NaN;
  if (Number.isFinite(parsed) && parsed >= 1) return Math.min(Math.floor(parsed), HISTORY_MAX_COMMITS_CLAMP);
  return HISTORY_MAX_COMMITS_PER_DOC;
}

/** Resolves the per-document sidecar bytes cap (explicit > env > default). Never below 1. L1: clamped to HISTORY_MAX_SIDECAR_BYTES_CLAMP. */
export function resolveHistoryMaxSidecarBytes(
  explicit?: number,
  env: NodeJS.ProcessEnv = process.env
): number {
  if (typeof explicit === 'number' && Number.isFinite(explicit) && explicit >= 1) {
    return Math.min(Math.floor(explicit), HISTORY_MAX_SIDECAR_BYTES_CLAMP);
  }
  const raw = (env[HISTORY_MAX_SIDECAR_BYTES_ENV] ?? '').trim();
  const parsed = raw ? Number.parseInt(raw, 10) : NaN;
  if (Number.isFinite(parsed) && parsed >= 1) return Math.min(Math.floor(parsed), HISTORY_MAX_SIDECAR_BYTES_CLAMP);
  return HISTORY_MAX_SIDECAR_BYTES;
}

/** Best-effort recursive size of a sidecar repo dir (bytes). Never throws. */
export async function getSidecarBytes(repoDir: string): Promise<number> {
  let total = 0;
  const stack: string[] = [repoDir];
  while (stack.length > 0) {
    const dir = stack.pop() as string;
    let entries: Dirent[] = [];
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const entry of entries) {
      const full = path.join(dir, entry.name);
      try {
        if (typeof entry?.isSymbolicLink === 'function' && entry.isSymbolicLink()) continue;
        if (typeof entry?.isDirectory === 'function' && entry.isDirectory()) {
          stack.push(full);
          continue;
        }
        if (typeof entry?.isFile === 'function' && !entry.isFile()) continue;
        const st = await fsp.stat(full);
        if (st.isDirectory()) stack.push(full);
        else if (st.isFile()) total += st.size;
      } catch {
        /* skip unreadable */
      }
    }
  }
  return total;
}

/**
 * The number of versions in a history folder, which `getRepoDir` finds. It returns 0 when the history cannot be read, and never throws.
 */
export async function getHistoryCommitCount(repoDir: string): Promise<number> {
  try {
    await assertUsableSidecarGit(repoDir);
    const commits = await git.log({ fs, dir: repoDir });
    return Array.isArray(commits) ? commits.length : 0;
  } catch {
    return 0;
  }
}

const GIT_INITIALIZATION_LOCK = '.astra-init.lock';
function gitInitializationLockPath(repoDir: string): string { return path.join(repoDir, GIT_INITIALIZATION_LOCK); }
function gitInitializationIncompleteError(repoDir: string): Error & { code: string; remedy: string } {
  return Object.assign(new Error(`History initialization is incomplete at ${repoDir}.`), {
    code: 'E_STATE',
    remedy: 'Stop other ASTra processes using this document, inspect the history directory, then run `astra history <file> --init` to record a baseline.',
  });
}
async function gitInitializationLockExists(repoDir: string): Promise<boolean> {
  const file = gitInitializationLockPath(repoDir);
  try {
    const st = await fsp.lstat(file);
    if (!st.isFile() || st.isSymbolicLink()) throw Object.assign(new Error(`Unsafe history initialization lock: ${file}`), { code: 'E_SANDBOX' });
    return true;
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'ENOENT') return false;
    throw error;
  }
}
/**
 * Describe who recorded an initialization lock. The answer is evidence, not proof: a pid that is not found on
 * this host does not show that deleting the lock is safe (other hosts, other PID namespaces and reused pids
 * look the same), so an unclear case says so.
 */
async function describeInitializationLock(file: string): Promise<string> {
  let record: { pid?: unknown; hostname?: unknown; startedAt?: unknown } = {};
  try {
    const st = await fsp.lstat(file);
    if (st.isFile() && !st.isSymbolicLink() && st.size <= 4096) record = JSON.parse(await fsp.readFile(file, 'utf8')) as typeof record;
  } catch { /* unreadable or malformed: described below as unknown */ }
  const pid = typeof record.pid === 'number' && Number.isInteger(record.pid) && record.pid > 0 ? record.pid : undefined;
  const hostname = typeof record.hostname === 'string' ? record.hostname.slice(0, 255) : undefined;
  const started = typeof record.startedAt === 'string' ? ` since ${record.startedAt.slice(0, 40)}` : '';
  if (pid === undefined) return `the lock does not record its owner${started}; cannot tell whether an initializer is still running`;
  if (hostname === undefined) return `owner pid ${pid}, host not recorded${started}; cannot tell whether it is still running`;
  if (hostname !== os.hostname()) return `owner pid ${pid} on host ${hostname}${started}; this host is ${os.hostname()}, cannot tell whether it is still running`;
  try {
    process.kill(pid, 0);
    return `owner pid ${pid} on this host${started}; that process is running`;
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'EPERM') return `owner pid ${pid} on this host${started}; that process is running`;
    if ((error as NodeJS.ErrnoException)?.code === 'ESRCH') return `owner pid ${pid} on this host${started}; that process was not found (this alone does not prove the lock is stale)`;
    return `owner pid ${pid} on this host${started}; cannot tell whether it is still running`;
  }
}
async function gitInitializationConflictError(file: string): Promise<Error & { code: string; remedy: string }> {
  return Object.assign(new Error(`Another or interrupted ASTra history initialization is marked at ${file} (${await describeInitializationLock(file)}).`), {
    code: 'E_CONFLICT',
    remedy: `Do not delete the lock while any ASTra process (an agent, a pipeline or a CLI run) may be using this document. Once you have made sure none is, delete ${file}; if the history then has no commits, run \`astra history <file> --init\`. ASTra never removes the lock itself.`,
  });
}
/**
 * Commit count that answers 0 only for a repository with no commits yet. A history that cannot be read (a
 * transient I/O error, a corrupt ref) is an error, not "no commits": `getHistoryCommitCount` maps both to 0,
 * which is fine for display but would make a damaged history look like an interrupted initialization.
 */
async function countCommitsStrict(repoDir: string): Promise<number> {
  await assertUsableSidecarGit(repoDir);
  try {
    return (await git.log({ fs, dir: repoDir })).length;
  } catch (error) {
    if (await isUnbornHistory(repoDir)) return 0;
    throw error;
  }
}
export async function assertGitHistoryReady(repoDir: string): Promise<void> {
  await assertNoGitInitializationInProgress(repoDir);
  if (await countCommitsStrict(repoDir) === 0) throw gitInitializationIncompleteError(repoDir);
}
export async function assertNoGitInitializationInProgress(repoDir: string): Promise<void> {
  if (await gitInitializationLockExists(repoDir)) throw await gitInitializationConflictError(gitInitializationLockPath(repoDir));
}
/**
 * Call this before you change a file that records history. It throws the error that a save would throw when another process is still starting the history, or when an interrupted start
 * left no version, so that a save never changes the file and then has to undo it. Another process can still start between this check and the save. The check narrows that window and does not close it.
 */
export async function assertHistoryReadyForWrite(docPath: string): Promise<void> {
  const repoDir = getRepoDir(docPath);
  await assertNoGitInitializationInProgress(repoDir);
  if (fs.existsSync(path.join(repoDir, '.git'))) await assertGitHistoryReady(repoDir);
}
async function withGitInitializationLock<T>(repoDir: string, run: () => Promise<T>): Promise<T> {
  const file = gitInitializationLockPath(repoDir);
  assertWriteTargetNoSymlink(file);
  const token = crypto.randomUUID();
  let handle: fs.promises.FileHandle;
  try {
    handle = await fsp.open(file, fs.constants.O_WRONLY | fs.constants.O_CREAT | fs.constants.O_EXCL | fs.constants.O_NOFOLLOW, 0o600);
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === 'EEXIST') throw await gitInitializationConflictError(file);
    throw error;
  }
  let primaryError: unknown;
  let result: T;
  try {
    await handle.writeFile(JSON.stringify({ version: 2, pid: process.pid, hostname: os.hostname(), token, startedAt: new Date().toISOString() }));
    await handle.sync();
    result = await run();
  } catch (error) {
    primaryError = error;
  }
  await handle.close().catch(() => undefined);
  let cleanupError: unknown;
  try {
    const current = JSON.parse(await fsp.readFile(file, 'utf8')) as { token?: string };
    if (current.token !== token) throw Object.assign(new Error(`History initialization lock ownership changed; left in place: ${file}`), { code: 'E_CONFLICT' });
    await fsp.unlink(file);
  } catch (error) {
    cleanupError = error;
  }
  if (cleanupError && (cleanupError as NodeJS.ErrnoException)?.code !== 'ENOENT') {
    if (primaryError) {
      const cause = primaryError instanceof Error ? primaryError.message : String(primaryError);
      throw Object.assign(new Error(`${cause}; initialization lock cleanup failed: ${cleanupError instanceof Error ? cleanupError.message : String(cleanupError)}`), { code: 'E_IO', lockPath: file });
    }
    throw Object.assign(new Error(`History initialization lock cleanup failed: ${cleanupError instanceof Error ? cleanupError.message : String(cleanupError)}`), { code: 'E_IO', lockPath: file });
  }
  if (cleanupError && !primaryError) throw Object.assign(new Error(`History initialization finished, but its lock file disappeared while it ran: ${file}. Another process or a cleaner may have removed it, so exclusivity is not guaranteed for this run. Inspect the history with \`astra history <file>\` before relying on it.`), { code: 'E_CONFLICT' });
  if (primaryError) throw primaryError;
  return result!;
}

/**
 * R-6 tombstone warning (decision Q3 option B): deleting the `.astra/`
 * sidecar used to silently regenerate a lookalike fresh chain, hiding the
 * loss of prior history. Full append-only protection is deferred; this
 * layer only warns, never blocks opening.
 *
 * SIGNAL (documented): a small registry file
 * `<docDir>/.astra/.astra-tombstones.json` records every basename that has ever
 * reached a valid git chain (written after a successful init, refreshed on
 * every intact ensure). It lives in `.astra/` so that nothing of ASTra lies loose
 * in a person's folder; it survives the removal of one document's history
 * (`.astra/<name>/`), not the removal of the whole `.astra/` folder. When ensureAstraGitRepo finds no valid `.git/` chain
 * for a basename the registry knows, the old chain was almost certainly
 * removed and a warning is recorded on the typed channel
 * (getSidecarHistoryWarning and the `warning` field on getHistory results;
 * library code stays silent, CLI remains the logging surface).
 *
 * WHY NOT mtime (reason for registry-outside-sidecar): document mtime
 * cannot serve as the removal signal because an old-but-never-opened docx
 * (no sidecar yet, old mtime) is indistinguishable from a docx whose
 * sidecar was deleted (no sidecar now, old mtime). mtime also moves on
 * every save/export, so it cannot name which basename once had history.
 * The registry instead records explicit first-seen proof that a basename
 * once reached a valid chain, plus its last-known head oid for
 * restart-durable mismatch detection.
 *
 * Honest gaps: removing the registry file alongside the sidecar is
 * indistinguishable from a first open (no warning); a corrupt registry is
 * treated as no signal; reuse of a basename after an intentional discard
 * (discardUntitledDraft removes the sidecar on purpose) can warn
 * spuriously — the text says "possible" for exactly this reason.
 * Detection is advisory and best-effort: all registry IO is wrapped so it
 * can never fail an open, commit, or ensure.
 */
export const SIDECAR_TOMBSTONE_FILENAME = '.astra-tombstones.json';

/**
 * Makes the `.astra` folder beside documents invisible to a person's own git repository: a `.gitignore` that holds `*`. One that is already there, whatever it
 * holds, is left alone. Best effort, and only for a folder named `.astra`.
 */
export function ignoreSidecarFolder(folder: string): void {
  if (path.basename(folder) !== '.astra') return;
  try {
    // `wx` fails on any entry of that name, a symlink included, so nothing is followed or replaced.
    fs.writeFileSync(path.join(folder, '.gitignore'), '*\n', { flag: 'wx', mode: 0o600 });
  } catch {
    /* already there, or the folder cannot be written */
  }
}

/** Pending regeneration warnings, keyed by resolved repo dir. */
const sidecarRegenWarnings = new Map<string, string>();

function resolveDocIdentity(target: string): { registryDir: string; base: string } | null {
  try {
    const root = historyRoot();
    if (!isRepoDirTarget(target)) {
      const docDir = path.dirname(target);
      return { registryDir: root !== null ? path.join(root, historyKey(docDir)) : path.join(docDir, '.astra'), base: path.basename(target) };
    }
    // Repo-dir form: only the exact `<docDir>/.astra/<base>` shape (or
    // `<history root>/<key>/<base>`) maps back to a document; deeper in-repo
    // paths carry no basename signal.
    const parent = path.dirname(target);
    if (root !== null && path.resolve(path.dirname(parent)) === root) {
      return { registryDir: parent, base: path.basename(target) };
    }
    if (path.basename(parent) !== '.astra') return null;
    return { registryDir: parent, base: path.basename(target) };
  } catch {
    return null;
  }
}

type TombstoneRegistry = Record<
  string,
  { firstSeenAt: number; lastSeenAt: number; head: string | null; warned?: boolean }
>;

function tombstoneRegistryPath(registryDir: string): string {
  return path.join(registryDir, SIDECAR_TOMBSTONE_FILENAME);
}

/** Sync write (see recordSidecarSeen); the folder may not exist yet under a history root. */
function writeTombstoneRegistry(registryDir: string, reg: TombstoneRegistry): void {
  fs.mkdirSync(registryDir, { recursive: true, mode: 0o700 });
  ignoreSidecarFolder(registryDir);
  fs.writeFileSync(tombstoneRegistryPath(registryDir), JSON.stringify(reg), 'utf8');
  if (process.platform !== 'win32') {
    try {
      fs.chmodSync(tombstoneRegistryPath(registryDir), 0o600);
    } catch {
      /* best-effort */
    }
  }
}

/** Best-effort current HEAD oid for durability comparison. Never throws. */
async function getRepoHeadOid(repoDir: string): Promise<string | null> {
  try {
    const commits = await git.log({ fs, dir: repoDir, depth: 1 });
    const oid = (commits as Array<{ oid?: unknown }>)[0]?.oid;
    if (typeof oid === 'string' && oid.length > 0) return oid;
  } catch {
    /* fall through to resolveRef */
  }
  try {
    const oid = await git.resolveRef({ fs, dir: repoDir, ref: 'HEAD' });
    return typeof oid === 'string' && oid.length > 0 ? oid : null;
  } catch {
    return null;
  }
}

/**
 * Checks whether a stored head oid is still reachable in the current chain.
 * Returns true (continuity / normal appends), false (replacement: old head
 * gone), or null when the log cannot be read (unknown — caller must stay
 * silent and never block). Never throws.
 */
async function isOidPresent(repoDir: string, oid: string): Promise<boolean | null> {
  try {
    const commits = await git.log({ fs, dir: repoDir });
    for (const c of commits as Array<{ oid?: unknown }>) {
      if (c.oid === oid) return true;
    }
    return false;
  } catch {
    try {
      await git.readCommit({ fs, dir: repoDir, oid });
      return true;
    } catch {
      return null;
    }
  }
}

async function readTombstoneRegistry(registryDir: string): Promise<TombstoneRegistry | null> {
  try {
    // Sync read by design (see recordSidecarSeen): tiny payload, and it
    // keeps registry IO off the async fault-injection surface.
    const raw = fs.readFileSync(tombstoneRegistryPath(registryDir), 'utf8');
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    return parsed as TombstoneRegistry;
  } catch {
    return null;
  }
}

async function recordSidecarSeen(registryDir: string, base: string, head?: string | null): Promise<void> {
  try {
    if (!base || base === '.' || base === '..' || base.includes('/') || base.includes('\\')) return;
    const existing = await readTombstoneRegistry(registryDir);
    const reg: TombstoneRegistry = existing ?? {};
    const now = Date.now();
    const prev = reg[base];
    const firstSeenAt = prev && typeof prev.firstSeenAt === 'number' ? prev.firstSeenAt : now;
    const prevHead = prev && typeof prev.head === 'string' && prev.head.length > 0 ? prev.head : null;
    const prevWarned = prev && prev.warned === true;
    const nextHead =
      typeof head === 'string' && head.length > 0
        ? head
        : prevHead;
    reg[base] = { firstSeenAt, lastSeenAt: now, head: nextHead, warned: prevWarned || undefined };
    // Sync write by design: the payload is under 1KB, sync read-modify-write
    // is atomic in-process (no interleave between concurrent ensures), and it
    // keeps registry IO off the async `fs.promises.writeFile` surface that
    // fault-injection suites spy on — a registry write must never absorb an
    // injected outage aimed at the document write nor inflate its call count.
    writeTombstoneRegistry(registryDir, reg);
  } catch {
    /* advisory only — never fail the caller */
  }
}

/**
 * Persists the R-6 regeneration signal so a post-restart ensure still
 * re-warns even when the regenerated initial oid collides deterministically
 * with the stored head (same XML, same second). Preserves the stored old
 * head; only flips the warned flag. Never throws.
 */
async function markTombstoneWarned(registryDir: string, base: string): Promise<void> {
  try {
    if (!base || base === '.' || base === '..' || base.includes('/') || base.includes('\\')) return;
    const existing = await readTombstoneRegistry(registryDir);
    const reg: TombstoneRegistry = existing ?? {};
    const now = Date.now();
    const prev = reg[base];
    const head = prev && typeof prev.head === 'string' && prev.head.length > 0 ? prev.head : null;
    const firstSeenAt = prev && typeof prev.firstSeenAt === 'number' ? prev.firstSeenAt : now;
    reg[base] = { firstSeenAt, lastSeenAt: now, head, warned: true };
    writeTombstoneRegistry(registryDir, reg);
  } catch {
    /* advisory only */
  }
}

function buildSidecarRemovedWarning(base: string): string {
  return (
    `[ASTra] WARNING: possible history removal for '${base}' — the .astra/ ` +
    `sidecar was missing despite previously recorded history, so a fresh ` +
    `history chain was started. Earlier commits may have been removed with ` +
    `the deleted sidecar. Opening continues normally; full append-only ` +
    `protection is deferred.`
  );
}

/**
 * Response-field accessor for the R-6 tombstone warning. Open/history
 * callers (openDocument, getVersionHistory, MCP history tools) should
 * include this string in their responses alongside the normal payload:
 * it carries the warning recorded at regeneration time.
 * Returns the warning recorded by the most recent regenerating ensure,
 * or null when the chain is intact. Never throws.
 */
export function getSidecarHistoryWarning(target: string): string | null {
  try {
    const repoDir = isRepoDirTarget(target) ? target : getRepoDir(target);
    return sidecarRegenWarnings.get(path.resolve(repoDir)) ?? null;
  } catch {
    return null;
  }
}

/** Test hook: clears the pending R-6 warning for one document. Never throws. */
export function clearSidecarHistoryWarning(target: string): void {
  try {
    const repoDir = isRepoDirTarget(target) ? target : getRepoDir(target);
    sidecarRegenWarnings.delete(path.resolve(repoDir));
  } catch {
    /* ignore */
  }
}

/**
 * R-6 check run by ensureAstraGitRepo. Intact chains (`.git/` present)
 * refresh the registry and drop any stale warning; a missing chain for a
 * registry-known basename records a warning on the typed channel.
 * Intact chains compare the current HEAD against the registry's last-known
 * head: normal appends retain the old oid (adopt the new head, stay
 * silent) while a regenerated chain drops it (preserve the old head so a
 * post-restart ensure still mismatches, and re-record). Never throws; never
 * blocks the caller.
 */
async function checkSidecarTombstone(target: string, repoDir: string): Promise<void> {
  const ident = resolveDocIdentity(target);
  if (!ident) return;
  const key = path.resolve(repoDir);
  let hasGit = false;
  try {
    hasGit = (await fsp.stat(path.join(repoDir, '.git'))).isDirectory();
  } catch {
    hasGit = false;
  }
  if (hasGit) {
    // A warning already pending in this process (set by the leading
    // missing-chain ensure before this intact re-init/commit) must survive:
    // deterministic re-init oids can equal the stored head, so head-equality
    // below must not clear a just-recorded warning. Persist the flag for
    // post-restart durability, refresh lastSeen only, keep the stored head.
    if (sidecarRegenWarnings.has(key)) {
      try {
        await markTombstoneWarned(ident.registryDir, ident.base);
      } catch {
        /* ignore */
      }
      try {
        await recordSidecarSeen(ident.registryDir, ident.base);
      } catch {
        /* ignore */
      }
      return;
    }
    let currentHead: string | null = null;
    try {
      currentHead = await getRepoHeadOid(repoDir);
    } catch {
      currentHead = null;
    }
    let entry: { firstSeenAt: number; lastSeenAt: number; head: string | null; warned?: boolean } | undefined;
    try {
      const reg = await readTombstoneRegistry(ident.registryDir);
      entry = reg?.[ident.base];
    } catch {
      entry = undefined;
    }
    if (!entry) {
      // First intact sighting (also silently adopts pre-tombstone repos):
      // record the current head and drop any stale in-memory warning.
      await recordSidecarSeen(ident.registryDir, ident.base, currentHead);
      sidecarRegenWarnings.delete(key);
      return;
    }
    // Persisted regeneration flag (set before a restart): re-warn even when
    // heads collide deterministically. Never auto-clears; only the test hook
    // clears in-memory state, and the flag keeps the next ensure loud.
    if (entry.warned === true) {
      await recordSidecarSeen(ident.registryDir, ident.base);
      if (!sidecarRegenWarnings.has(key)) {
        const msg = buildSidecarRemovedWarning(ident.base);
        sidecarRegenWarnings.set(key, msg);
      }
      return;
    }
    const storedHead =
      entry && typeof entry.head === 'string' && entry.head.length > 0 ? entry.head : null;
    if (!storedHead || !currentHead || storedHead === currentHead) {
      // Continuity (or unknown head on either side): adopt the current head
      // when known, refresh timestamps, clear any stale warning.
      if (currentHead) await recordSidecarSeen(ident.registryDir, ident.base, currentHead);
      else await recordSidecarSeen(ident.registryDir, ident.base);
      sidecarRegenWarnings.delete(key);
      return;
    }
    // Heads differ: distinguish normal appends (old oid still reachable)
    // from a regenerated chain (old oid gone).
    let oldPresent: boolean | null = null;
    try {
      oldPresent = await isOidPresent(repoDir, storedHead);
    } catch {
      oldPresent = null;
    }
    if (oldPresent === true) {
      await recordSidecarSeen(ident.registryDir, ident.base, currentHead);
      sidecarRegenWarnings.delete(key);
      return;
    }
    if (oldPresent === false) {
      // Replacement: preserve the stored old head (durability across
      // restarts — overwriting it would make the next ensure look intact),
      // refresh lastSeen only, persist the warned flag, and re-warn when
      // in-memory state is empty (e.g. after a restart).
      await recordSidecarSeen(ident.registryDir, ident.base);
      try {
        await markTombstoneWarned(ident.registryDir, ident.base);
      } catch {
        /* ignore */
      }
      if (!sidecarRegenWarnings.has(key)) {
        const msg = buildSidecarRemovedWarning(ident.base);
        sidecarRegenWarnings.set(key, msg);
      }
      return;
    }
    // Unknown (log unreadable): leave the stored head untouched and keep the
    // current warning state; never block the caller.
    try {
      await recordSidecarSeen(ident.registryDir, ident.base);
    } catch {
      /* ignore */
    }
    return;
  }
  // No valid chain. This is proof of removal only when the registry knows
  // this basename: a crashed first init leaves no entry, so it stays silent.
  const reg = await readTombstoneRegistry(ident.registryDir);
  if (reg && Object.prototype.hasOwnProperty.call(reg, ident.base)) {
    if (!sidecarRegenWarnings.has(key)) {
      const msg = buildSidecarRemovedWarning(ident.base);
      sidecarRegenWarnings.set(key, msg);
    }
    try {
      await markTombstoneWarned(ident.registryDir, ident.base);
    } catch {
      /* advisory only */
    }
  }
}

/**
 * Refuse a sidecar whose `.git` entry is not a repository directory (reads and
 * writes alike). Mirrors
 * the CLI history classifier (sidecarGitState in packages/cli/src/cli/
 * history-cmd.ts): a real directory is a usable repo; a symlink is followed
 * like isomorphic-git follows it — a link to a real directory is usable, a
 * link to a file or a broken link is stray; any other entry kind (e.g. a
 * crafted `gitdir:` redirect file) is stray. Absent stays absent (the
 * auto-init path is unchanged). A stray entry is never followed: isomorphic-
 * git would resolve a `gitdir:` redirect and write objects/refs into the
 * target outside the sidecar.
 */
async function assertUsableSidecarGit(repoDir: string): Promise<void> {
  const gitPath = path.join(repoDir, '.git');
  let entry: fs.Stats;
  try {
    entry = await fsp.lstat(gitPath);
  } catch {
    return;
  }
  let usable = false;
  if (entry.isSymbolicLink()) {
    try {
      usable = (await fsp.stat(gitPath)).isDirectory();
    } catch {
      usable = false;
    }
  } else {
    usable = entry.isDirectory();
  }
  if (!usable) {
    throw toError(
      'E_IO',
      'the history sidecar for this document has a ".git" entry that is not a repository directory — ' +
        'refusing to open or write it (a stray .git file can redirect the repository outside the sidecar).',
      'Remove the stray ".git" entry inside the ".astra/<basename>/" sidecar directory, then retry — ' +
        'the sidecar repository is recreated on the next history init or save.'
    );
  }
}

/**
 * T-4: Ensure .astra repository directory exists with restrictive 0o700 POSIX permissions.
 * Pre-existing 0755 trees (created before this policy) are migrated: the repo
 * dir itself is always chmodded and the existing subtree walked best-effort.
 * All chmod work is POSIX-only (skipped on Windows) and never throws.
 */
export async function ensureAstraGitRepo(target: string): Promise<string> {
  const repoDir = isRepoDirTarget(target) ? target : getRepoDir(target);
  // Fail closed before any write when `.git` is a stray entry (redirect file,
  // symlink to a file, broken symlink): never follow it into another target.
  await assertUsableSidecarGit(repoDir);
  await fsp.mkdir(repoDir, { recursive: true, mode: 0o700 });
  ignoreSidecarFolder(path.dirname(repoDir));
  if (process.platform !== 'win32') {
    await chmod0700BestEffort(repoDir);
    const parent = path.dirname(repoDir);
    const root = historyRoot();
    if (path.basename(parent) === '.astra' || (root !== null && path.resolve(path.dirname(parent)) === root)) {
      await chmod0700BestEffort(parent);
    }
    await migrateExistingTree0700(repoDir);
  }
  // R-6 tombstone check: advisory only, never throws, never blocks opening.
  try {
    await checkSidecarTombstone(target, repoDir);
  } catch {
    /* warning path must never fail the ensure */
  }
  return repoDir;
}

/**
 * Starts the history of a document. It records the first version, named `Initial state`, and returns the history folder. `initialXml` is the document XML and `extraFiles`
 * the other package parts. `originalBytes` is the exact file, kept so that `exportOriginal` can give it back.
 */
export async function initAstraRepo(
  docPath: string,
  initialXml: string,
  extraFiles?: Record<string, string | Buffer>,
  originalBytes?: Buffer,
  author?: string
): Promise<string> {
  const repoDir = await ensureAstraGitRepo(docPath);
  await withGitInitializationLock(repoDir, async () => {
    // `git.log` is intentionally strict here. The best-effort history counter
    // maps unreadable history to zero, which is suitable for display but must
    // not authorize destructive repair of an existing, corrupt repository.
    await git.init({ fs, dir: repoDir });
    let commits: Awaited<ReturnType<typeof git.log>>;
    try {
      commits = await git.log({ fs, dir: repoDir });
    } catch (error) {
      // isomorphic-git reports an unborn branch as a missing ref. Treat that
      // as empty only when the repository has no branch or tag refs at all;
      // an unreadable existing ref must not authorize repair.
      if (!await isUnbornHistory(repoDir)) throw error;
      commits = [];
    }
    if (commits.length > 0) {
      throw Object.assign(new Error(`History is already initialized at ${repoDir}.`), { code: 'E_CONFLICT' });
    }
    // A zero-commit repository can be an interrupted prior initialization.
    // The explicit `history --init` repair records a fresh baseline, now
    // serialized with competing initializers.
    await clearUncommittedPackageParts(repoDir);
    // A snapshot can survive an initializer that was killed after publishing it and before its first commit.
    // It belongs to the bytes that initializer opened. If this retry opens different bytes, recording them as
    // the baseline would pair the old original with a baseline it never produced, and a later restore would
    // replace the changed document with the older one. Refuse and keep both files. Matching bytes resume.
    if (originalBytes) {
      const existing = await getOriginalInfo(path.resolve(docPath));
      if (existing.available && existing.sha256 !== originalSha256(originalBytes)) {
        const snapshotPath = path.join(repoDir, '.git', 'astra-original', 'original.snapshot');
        throw Object.assign(new Error(
          `History initialization refused: an interrupted earlier initialization left a retained original (sha256 ${existing.sha256}) that differs from this file (sha256 ${originalSha256(originalBytes)}), and no history was recorded.`,
        ), {
          code: 'E_CONFLICT',
          reason: 'original-mismatch',
          remedy: `Nothing was changed. The retained original may be the only copy of the earlier document: keep ${snapshotPath} (copy or rename it, do not delete it; \`astra history <file> --export-original <out>\` can still write its bytes to a new file), then run \`astra history <file> --init\` again once it is out of the way.`,
        });
      }
    }
    await captureOriginal(path.resolve(docPath), originalBytes);

    await writeAndAdd(repoDir, 'document.xml', initialXml);
    const writtenParts = await writeSnapshotParts(repoDir, extraFiles);
    await applySnapshotMarker(repoDir, await snapshotIsProvenComplete(repoDir, extraFiles, writtenParts));

    await git.commit({
      fs,
      dir: repoDir,
      author: { name: resolveCommitAuthor(author, 'ASTra'), email: 'astra@attentionform.com' },
      message: 'Initial state'
    });
  });

  // R-6: record the new head durably. Re-runs the tombstone check so a
  // regenerated chain preserves the stored old head (post-restart mismatch
  // still warns) instead of overwriting it; first chains are recorded with
  // their head. Never clears a warning set by the leading ensure.
  try {
    await checkSidecarTombstone(docPath, repoDir);
  } catch {
    /* advisory only — never fail the open */
  }

  return repoDir;
}

/**
 * Records a new version in the history of a document and returns its id. `xmlContent` is the document XML, `message` is the text of the entry, and `author` is its author (`ASTra Agent` when omitted).
 * `extraFiles` maps part names to the other package parts to record, and `deletedFiles` names parts to drop. It throws `E_QUOTA` when the history would pass `limits`
 * (1000 versions and 500 MB by default) and leaves the history unchanged.
 */
export async function commitChange(
  docPath: string,
  xmlContent: string,
  message: string,
  extraFiles?: Record<string, string | Buffer>,
  deletedFiles?: string[],
  author?: string,
  limits?: HistoryQuotaLimits
): Promise<string> {
  const maxCommits = resolveHistoryMaxCommits(limits?.maxCommits);
  const maxSidecarBytes = resolveHistoryMaxSidecarBytes(limits?.maxSidecarBytes);
  const repoDir = await ensureAstraGitRepo(docPath);
  await assertGitHistoryReady(repoDir);

  // Quota gate BEFORE any write: commit count first (cheap), then sidecar
  // bytes (current + incoming). Loud E_QUOTA names the raise-the-limit
  // remedy and leaves history untouched.
  const existingCommits = await getHistoryCommitCount(repoDir);
  if (existingCommits + 1 > maxCommits) {
    throw Object.assign(
      new Error(
        `${HISTORY_QUOTA_CODE}: save_document refused: history for '${docPath}' would reach ` +
          `${existingCommits + 1} commits, exceeding cap ${maxCommits} commits. ` +
          `Raise the limit via ${HISTORY_MAX_COMMITS_ENV} or commitChange limits.maxCommits.`
      ),
      {
        code: HISTORY_QUOTA_CODE,
        remedy:
          `History is capped at ${HISTORY_MAX_COMMITS_PER_DOC} commits per document by default. ` +
          `Raise the limit via ${HISTORY_MAX_COMMITS_ENV} or commitChange limits.maxCommits, ` +
          `or archive/prune history before saving again.`,
      }
    );
  }
  try {
    const currentBytes = await getSidecarBytes(repoDir);
    let incoming = Buffer.byteLength(xmlContent, 'utf8');
    if (extraFiles) {
      for (const content of Object.values(extraFiles)) {
        if (typeof content === 'string') incoming += Buffer.byteLength(content, 'utf8');
        else if (Buffer.isBuffer(content)) incoming += (content as Buffer).length;
        else {
          const maybe = content as unknown as { length?: unknown };
          if (maybe && typeof maybe.length === 'number') incoming += maybe.length as number;
        }
      }
    }
    if (currentBytes + incoming > maxSidecarBytes) {
      throw Object.assign(
        new Error(
          `${HISTORY_QUOTA_CODE}: save_document refused: sidecar for '${docPath}' would reach ` +
            `${currentBytes + incoming} bytes, exceeding cap ${maxSidecarBytes} bytes. ` +
            `Raise the limit via ${HISTORY_MAX_SIDECAR_BYTES_ENV} or commitChange limits.maxSidecarBytes.`
        ),
        {
          code: HISTORY_QUOTA_CODE,
          remedy:
            `History sidecar is capped at ${HISTORY_MAX_SIDECAR_BYTES} bytes per document by default. ` +
            `Raise the limit via ${HISTORY_MAX_SIDECAR_BYTES_ENV} or commitChange limits.maxSidecarBytes, ` +
            `or reduce document media before saving again.`,
        }
      );
    }
  } catch (err: unknown) {
    if ((err as { code?: unknown } | null)?.code === HISTORY_QUOTA_CODE) throw err;
    /* size probe is best-effort: unreadable sidecar never blocks a commit */
  }

  // Refuse an unrecordable name before anything is written, so a failure never leaves a half-staged index.
  if (extraFiles) {
    for (const name of Object.keys(extraFiles)) if (!isTraversalName(name) && isTrackedPackageFile(name)) historyPathFor(name);
  }
  await writeAndAdd(repoDir, 'document.xml', xmlContent);
  const writtenParts = await writeSnapshotParts(repoDir, extraFiles);
  // OP-14: remove package files deleted from the live package so stale media
  // does not linger in git history. Explicit deletedFiles win; otherwise, when
  // the caller supplied a complete extraFiles snapshot, auto-detect tracked
  // files present in the repo but absent from the new package.
  try {
    const toDelete = new Set<string>();
    if (deletedFiles) {
      for (const name of deletedFiles) {
        if (!isTrackedPackageFile(name) || isTraversalName(name)) continue;
        toDelete.add(historyPathFor(name));
      }
    }
    if (extraFiles) {
      const newTracked = writtenParts;
      // Auto-detect via git index (authoritative tracked set).
      try {
        const tracked: string[] = await git.listFiles({ fs, dir: repoDir });
        for (const t of tracked) {
          const rel = toRepoRelative(t);
          if (isRepoPartPath(rel) && !newTracked.has(rel)) {
            toDelete.add(rel);
          }
        }
      } catch {
        /* fall through to disk scan */
      }
      // Auto-detect via working-tree scan (catches stray on-disk files).
      try {
        const onDisk = await listRepoPaths(repoDir);
        for (const rel of onDisk) {
          if (isRepoPartPath(rel) && !newTracked.has(rel)) {
            toDelete.add(rel);
          }
        }
      } catch {
        /* best-effort */
      }
    }
    for (const rel of toDelete) {
      if (isTraversalName(rel)) continue;
      const fullPath = path.join(repoDir, rel);
      try {
        await fsp.unlink(fullPath);
      } catch {
        /* already gone — still remove from index */
      }
      try {
        await git.remove({ fs, dir: repoDir, filepath: rel });
      } catch {
        /* not tracked — nothing to unstage */
      }
    }
  } catch {
    /* deletion cleanup is best-effort; never fail the commit */
  }
  // Written last, and only when the index provably holds the supplied snapshot and nothing else.
  await applySnapshotMarker(repoDir, await snapshotIsProvenComplete(repoDir, extraFiles, writtenParts));
  const sha = await git.commit({
    fs,
    dir: repoDir,
    author: { name: resolveCommitAuthor(author), email: 'astra@attentionform.com' },
    message
  });

  // R-6: adopt the new head so the registry tracks the latest oid (a stale
  // initial head can collide deterministically with a regenerated initial
  // commit). Warning-aware: when a regeneration warning is pending the check
  // preserves the old head and keeps the warning instead of overwriting.
  try {
    await checkSidecarTombstone(docPath, repoDir);
  } catch {
    /* advisory only — never fail the commit */
  }

  return sha;
}

/**
 * Whether the history of a document is set up. See `state` for the values.
 */
export interface HistoryInitializationState {
  /** `absent`: there is no history and none is being started. `in-progress`: another process is starting one, or an earlier start was interrupted. `incomplete`: the history has no version, or its first version is not a complete snapshot. `complete`: the first version, `Initial state`, exists and is a complete snapshot. Later edits do not change this. */
  state: 'absent' | 'in-progress' | 'incomplete' | 'complete';
  detail?: string;
}
/**
 * Says whether the history of a document is set up: `absent`, `in-progress`, `incomplete` or `complete`, with a `detail` when it is not complete.
 * It changes nothing and never throws.
 */
export async function getHistoryInitializationState(docPath: string): Promise<HistoryInitializationState> {
  const repoDir = getRepoDir(docPath);
  try {
    if (await gitInitializationLockExists(repoDir)) {
      return { state: 'in-progress', detail: 'Another ASTra process holds the history initialization lock (or it was interrupted).' };
    }
    if (!fs.existsSync(path.join(repoDir, '.git'))) return { state: 'absent' };
    await assertUsableSidecarGit(repoDir);
    const commits = await git.log({ fs, dir: repoDir });
    if (commits.length === 0) return { state: 'incomplete', detail: 'History initialization is incomplete: no commit was recorded.' };
    const root = commits[commits.length - 1];
    const initial = await checkoutCommit(docPath, root.oid);
    if (!initial.complete) return { state: 'incomplete', detail: 'The first history commit is not a complete package snapshot.' };
    return { state: 'complete' };
  } catch (error) {
    return { state: 'incomplete', detail: error instanceof Error ? error.message : String(error) };
  }
}

/**
 * Lists the versions in the history of a document, newest first, as `{ commitId, message, author, timestamp }`. It throws when the document has no history yet.
 */
export async function getHistory(docPath: string) {
  const repoDir = getRepoDir(docPath);
  await assertNoGitInitializationInProgress(repoDir);
  // Reads obey the same rule as writes: a stray `.git` entry is never followed.
  await assertUsableSidecarGit(repoDir);
  let commits;
  try {
    commits = await git.log({ fs, dir: repoDir });
  } catch {
    throw new Error(
      `Cannot read history for '${docPath}': no history exists yet (open or save the document first).`
    );
  }

  const entries = commits.map(c => ({
    commitId: c.oid,
    message: c.commit.message,
    author: c.commit.author.name,
    timestamp: new Date(c.commit.author.timestamp * 1000)
  }));
  // R-6 history response field: the tombstone warning (if any) rides along
  // as an enumerable `warning` so spread/Object.keys/IPC projections carry
  // it. Array extras never survive JSON.stringify even when enumerable, so
  // an explicit non-enumerable `toJSON` projection carries the warning for
  // JSON/IPC consumers that stringify the history value directly.
  // Never throws: a missing warning surfaces as null, never as a failure.
  let warning: string | null = null;
  try {
    warning = getSidecarHistoryWarning(docPath);
  } catch {
    warning = null;
  }
  Object.defineProperty(entries, 'warning', {
    value: warning,
    enumerable: true,
    writable: false,
    configurable: true,
  });
  Object.defineProperty(entries, 'toJSON', {
    value: function (this: Array<unknown> & { warning?: string | null }) {
      return { entries: Array.from(this), warning: this.warning ?? null };
    },
    enumerable: false,
    writable: false,
    configurable: true,
  });
  return entries;
}

/** Relative paths of every file in the history working tree, without reading their contents. */
async function listRepoPaths(repoDir: string): Promise<string[]> {
  const out: string[] = [];
  async function walk(dir: string, relBase: string): Promise<void> {
    let entries: Dirent[] = [];
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (entry.name === '.git') continue;
      const rel = relBase ? `${relBase}/${entry.name}` : entry.name;
      if (entry.isDirectory()) await walk(path.join(dir, entry.name), rel);
      else if (entry.isFile()) out.push(rel);
    }
  }
  await walk(repoDir, '');
  return out;
}

async function collectRepoFiles(repoDir: string): Promise<Map<string, Buffer>> {
  const out = new Map<string, Buffer>();
  async function walk(dir: string, relBase: string): Promise<void> {
    let entries: Dirent[] = [];
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (entry.name === '.git') continue;
      const full = path.join(dir, entry.name);
      const rel = relBase ? `${relBase}/${entry.name}` : entry.name;
      if (entry.isDirectory()) {
        await walk(full, rel);
      } else if (entry.isFile()) {
        try {
          out.set(rel, await fsp.readFile(full));
        } catch {
          /* skip unreadable */
        }
      }
    }
  }
  await walk(repoDir, '');
  return out;
}

/**
 * A version read back from the history. `xml` is the document XML and `extra` holds the other package parts that the version recorded. `complete` is true when the version recorded every part,
 * so a restore from it is exact. A version that an older ASTra recorded is not complete.
 */
export interface CommitPackage {
  xml: string;
  extra: Map<string, Buffer>;
  complete: boolean;
}

/**
 * Returns a function that says whether a package part may be replaced and deleted by a restore from this version. A complete version covers every part, and an older one covers fewer.
 */
export function trackedPredicateFor(target: { complete: boolean }): (entryName: string) => boolean {
  return target.complete ? isTrackedPackageFile : isLegacyTrackedPackageFile;
}

/**
 * The notice for a restore from a version that an older ASTra recorded. Such a restore is not exact, because the older version did not record every part of the package.
 */
export const INCOMPLETE_SNAPSHOT_WARNING =
  'This commit was recorded by an older ASTra version and predates complete snapshots: parts it never ' +
  'recorded (for example comment metadata, document properties, custom XML) keep their current content ' +
  'in the file, so the restore is not exact: those parts can be left without the content-type or ' +
  'relationship entries they had before. Restores to versions saved from now on are exact.';

/**
 * OP-14: undo that also restores media/rels/styles/headers. Performs the same
 * branch rewind + forced checkout as undo(), then reads every tracked working-
 * tree file back so callers can re-inject them into the live OOXML package.
 */
export async function undoPackage(
  docPath: string
): Promise<CommitPackage> {
  const repoDir = getRepoDir(docPath);
  // Same stray-`.git` refusal as the init/commit path: undo rewrites refs
  // and checks out the working tree, so a redirect must never be followed.
  await assertUsableSidecarGit(repoDir);
  let commits;
  try {
    commits = await git.log({ fs, dir: repoDir });
  } catch {
    throw new Error(
      `Cannot read history for '${docPath}': no history exists yet (open or save the document first).`
    );
  }

  if (commits.length <= 1) {
    throw new Error("Cannot undo: already at the initial state.");
  }

  const prevCommitOid = commits[1].oid;
  const currentBranch = await git.currentBranch({ fs, dir: repoDir }) || 'master';

  // Move the branch pointer back 1 commit
  await git.writeRef({
    fs,
    dir: repoDir,
    ref: `refs/heads/${currentBranch}`,
    value: prevCommitOid,
    force: true
  });

  // Checkout to sync the working directory
  await git.checkout({ fs, dir: repoDir, ref: currentBranch, force: true });

  const files = await collectRepoFiles(repoDir);
  const xmlBuf = files.get('document.xml');
  if (!xmlBuf) throw new Error('Undo failed: document.xml missing after checkout.');
  // OP-14: only tracked package files belong in extra — never leak
  // document.xml, .git internals, or stray working-tree files.
  const complete = isCompleteSnapshotMarker(files.get(SNAPSHOT_FORMAT_MARKER));
  // Only what the checked-out commit holds: a stray file left in the working tree is never a package part.
  const inCommit = new Set<string>(
    (await git.listFiles({ fs, dir: repoDir, ref: currentBranch })).map((t: string) => toRepoRelative(t))
  );
  const extra = new Map<string, Buffer>();
  for (const [rel, buf] of files) {
    if (!isRepoPartPath(rel) || !inCommit.has(rel)) continue;
    const name = entryNameFor(rel);
    if (!complete && !isLegacyTrackedPackageFile(name)) continue;
    extra.set(name, buf);
  }
  return { xml: xmlBuf.toString('utf8'), extra, complete };
}

export async function undo(docPath: string): Promise<string> {
  const { xml } = await undoPackage(docPath);
  return xml;
}

/**
 * Reads one version from the history and changes nothing: not the history, not the file. `commitId` is the id of a version, as `getHistory` returns it.
 * The result holds the document XML, the other parts of the package, and whether the version is a complete snapshot. Several reads can run at the same time.
 */
export async function checkoutCommit(
  docPath: string,
  commitId: string
): Promise<CommitPackage> {
  if (typeof commitId !== 'string' || commitId.length === 0) {
    throw new Error(`Cannot checkout: commit ${commitId} not found in history.`);
  }
  const repoDir = getRepoDir(docPath);
  await assertUsableSidecarGit(repoDir);
  let commits;
  try {
    commits = await git.log({ fs, dir: repoDir });
  } catch {
    throw new Error(
      `Cannot read history for '${docPath}': no history exists yet (open or save the document first).`
    );
  }
  const found = commits.some(c => c.oid === commitId);
  if (!found) {
    throw new Error(`Cannot checkout: commit ${commitId} not found in history.`);
  }

  // Walk the commit tree recursively, collecting blob paths.
  const blobs = new Map<string, string>();
  async function walkTree(treeOid: string, prefix: string): Promise<void> {
    let result: { tree: Array<{ path: string; oid: string; type: string }> };
    try {
      result = await git.readTree({ fs, dir: repoDir, oid: treeOid });
    } catch (err) {
      const cause = err instanceof Error ? err.message : String(err);
      throw new Error(
        `Checkout failed: cannot read tree '${treeOid}' at commit ${commitId}: ${cause}`
      );
    }
    for (const entry of result.tree) {
      const fullPath = prefix ? `${prefix}/${entry.path}` : entry.path;
      if (entry.type === 'blob') {
        blobs.set(fullPath, entry.oid);
      } else if (entry.type === 'tree') {
        await walkTree(entry.oid, fullPath);
      }
    }
  }

  let rootTreeOid: string;
  try {
    const { commit } = await git.readCommit({ fs, dir: repoDir, oid: commitId });
    rootTreeOid = (commit as { tree: string }).tree;
  } catch (err) {
    const cause = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Checkout failed: cannot read commit ${commitId}: ${cause}`
    );
  }
  await walkTree(rootTreeOid, '');

  const docBlobOid = blobs.get('document.xml');
  if (!docBlobOid) {
    throw new Error(`Checkout failed: document.xml missing at commit ${commitId}.`);
  }
  let docBlob: { blob: Uint8Array };
  try {
    docBlob = await git.readBlob({ fs, dir: repoDir, oid: docBlobOid });
  } catch (err) {
    const cause = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Checkout failed: cannot read blob 'document.xml' (${docBlobOid}) at commit ${commitId}: ${cause}`
    );
  }
  const xml = Buffer.from(docBlob.blob).toString('utf8');

  let complete = false;
  const markerOid = blobs.get(SNAPSHOT_FORMAT_MARKER);
  if (markerOid) {
    try {
      const marker = await git.readBlob({ fs, dir: repoDir, oid: markerOid });
      complete = isCompleteSnapshotMarker(marker.blob);
    } catch {
      complete = false;
    }
  }
  // An unmarked commit restores with the legacy rule, so only the parts that rule covers are returned.
  const trackedEntries = [...blobs.entries()].filter(
    ([rel]) => isRepoPartPath(rel) && (complete || isLegacyTrackedPackageFile(entryNameFor(rel)))
  );
  const extraBlobs = await Promise.all(
    trackedEntries.map(async ([rel, blobOid]) => {
      let blobResult: { blob: Uint8Array };
      try {
        blobResult = await git.readBlob({ fs, dir: repoDir, oid: blobOid });
      } catch (err) {
        const cause = err instanceof Error ? err.message : String(err);
        throw new Error(
          `Checkout failed: cannot read blob '${rel}' (${blobOid}) at commit ${commitId}: ${cause}`
        );
      }
      return [entryNameFor(rel), Buffer.from(blobResult.blob)] as const;
    })
  );
  const extra = new Map<string, Buffer>(extraBlobs);
  return { xml, extra, complete };
}

/** Whether the newest recorded version holds exactly this document.xml and these tracked files. True when nothing is recorded yet. */
export async function headHolds(docPath: string, xmlContent: string, extraFiles: Record<string, Buffer> = {}): Promise<boolean> {
  const entries = await getHistory(docPath);
  if (entries.length === 0) return true;
  const head = await checkoutCommit(docPath, entries[0]!.commitId);
  if (head.xml !== xmlContent) return false;
  return [...new Set([...head.extra.keys(), ...Object.keys(extraFiles)])].every((name) => {
    const [recorded, now] = [head.extra.get(name), extraFiles[name]];
    return recorded !== undefined && now !== undefined && recorded.equals(now);
  });
}

/**
 * Records the state a command is about to change, so one revert returns to it. Does nothing (returns
 * null) when the document has no usable history, or when the head of the history already holds exactly
 * this document.xml and these tracked files. Never throws: a history that cannot be read or written
 * leaves the command to carry on, and the caller reports null.
 */
export async function commitStateIfDiffersFromHead(
  docPath: string,
  xmlContent: string,
  message: string,
  extraFiles: Record<string, Buffer> = {},
  author?: string,
  required = false
): Promise<string | null> {
  try {
    const entries = await getHistory(docPath);
    if (entries.length === 0) return null;
    if (await headHolds(docPath, xmlContent, extraFiles)) return null;
    return await commitChange(docPath, xmlContent, message, extraFiles, undefined, author);
  } catch (err) {
    // `required`: the caller is about to destroy this state, so a version that cannot be recorded must stop it.
    if (required) throw err;
    return null;
  }
}
