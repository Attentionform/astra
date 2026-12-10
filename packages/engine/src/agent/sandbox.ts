/**
 * The folders that an agent may read and write. Every path that comes from a model goes through `resolve`, which refuses a path outside the roots
 * (after links are followed, so a link inside a root that points outside is refused), a hidden folder or file, a path with a null byte or a line
 * break, and a file that is not `.docx`.
 */
import * as path from 'node:path';
import { canonicalizeForAsset, isPathInsideDir } from '../sandbox/paths';
import { toError } from '../errors';

export class PathSandbox {
  readonly roots: readonly string[];

  /** `roots` are the folders that are allowed. They must be given: an agent that may read every file is not a sandbox. */
  constructor(roots: readonly string[]) {
    if (roots.length === 0) {
      throw toError('E_VALIDATION', 'The path sandbox needs at least one folder.', 'Pass roots: [folder] to createAgentToolkit, or use buffers only (no roots, and the open_document tool takes no path).');
    }
    this.roots = roots.map((r) => canonicalizeForAsset(path.resolve(r)));
  }

  /** The root that holds the path `raw` (a relative path is read from the first root), or an `E_SANDBOX` error. Any file type: for an image or another asset. */
  rootOf(raw: unknown): string {
    const where = `Use a file inside ${this.roots.join(' or ')}.`;
    if (typeof raw !== 'string' || raw.trim() === '') throw toError('E_SANDBOX', 'The path must be a non-empty string.', where);
    const trimmed = raw.trim();
    if (trimmed.includes('\0') || /%00/i.test(trimmed) || /[\r\n]/.test(trimmed)) throw toError('E_SANDBOX', 'The path is not usable.', 'Use a plain file path.');
    if (trimmed.split(/[\\/]/).includes('..')) throw toError('E_SANDBOX', 'The path contains "..".', where);
    const resolved = path.isAbsolute(trimmed) ? path.resolve(trimmed) : path.resolve(this.roots[0], trimmed);
    const canonical = canonicalizeForAsset(resolved);
    const root = this.roots.find((r) => canonical === r || isPathInsideDir(canonical, r));
    if (!root) throw toError('E_SANDBOX', `The path is outside the allowed folders (${this.roots.join(', ')}).`, where);
    return root;
  }

  /** The absolute path for `raw`, or an `E_SANDBOX` error (`E_VALIDATION` for a wrong extension) with a remedy. */
  resolve(raw: unknown): string {
    const where = `Use a .docx file inside ${this.roots.join(' or ')}.`;
    if (typeof raw !== 'string' || raw.trim() === '') throw toError('E_SANDBOX', 'The path must be a non-empty string.', where);
    const trimmed = raw.trim();
    if (trimmed.includes('\0') || /%00/i.test(trimmed)) throw toError('E_SANDBOX', 'The path contains a null byte.', 'Remove it and retry.');
    if (/[\r\n]/.test(trimmed)) throw toError('E_SANDBOX', 'The path contains a line break.', 'Remove it and retry.');
    if (trimmed.split(/[\\/]/).includes('..')) throw toError('E_SANDBOX', 'The path contains "..".', where);
    // A relative path is read from the first root, so an agent cannot depend on where the host process was started.
    const resolved = path.isAbsolute(trimmed) ? path.resolve(trimmed) : path.resolve(this.roots[0], trimmed);
    const canonical = canonicalizeForAsset(resolved);
    const root = this.roots.find((r) => canonical === r || isPathInsideDir(canonical, r));
    if (!root) throw toError('E_SANDBOX', `The path is outside the allowed folders (${this.roots.join(', ')}).`, where);
    if (path.relative(root, canonical).split(path.sep).some((segment) => segment.startsWith('.') && segment !== '.')) {
      throw toError('E_SANDBOX', 'The path has a hidden folder or file.', 'Use a path without a name that starts with a dot.');
    }
    const ext = path.extname(resolved).toLowerCase();
    if (ext !== '.docx') throw toError('E_VALIDATION', `The path must end in .docx (got "${ext || 'none'}").`, 'Pass a .docx file path.');
    return resolved;
  }
}
