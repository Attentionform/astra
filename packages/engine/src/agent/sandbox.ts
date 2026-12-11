/**
 * The folders that an agent may read and write. Every path that comes from a model goes through `resolve`, which refuses a path outside the roots
 * (after links are followed, so a link inside a root that points outside is refused), a hidden folder or file, a path with a null byte or a line
 * break, and a file that is not `.docx`.
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { canonicalizeForAsset, isPathInsideDir } from '../sandbox/paths';
import { toError } from '../errors';

export class PathSandbox {
  readonly roots: readonly string[];
  /** The roots as the host wrote them (a link not followed), so a path that names a root that way is hidden too. */
  private readonly given: readonly string[];

  /** `roots` are the folders that are allowed. They must be given: an agent that may read every file is not a sandbox. */
  constructor(roots: readonly string[]) {
    if (roots.length === 0) {
      throw toError('E_VALIDATION', 'The path sandbox needs at least one folder.', 'Pass roots: [folder] to createAgentToolkit, or use buffers only (no roots, and the open_document tool takes no path).');
    }
    this.roots = roots.map((r) => canonicalizeForAsset(path.resolve(r)));
    this.given = roots.map((r) => path.resolve(r));
  }

  /** The root that holds the path `raw` (a relative path is read from the first root), or an `E_SANDBOX` error. Any file type: for an image or another asset. */
  rootOf(raw: unknown): string {
    const where = 'Use a path relative to the allowed folders, such as images/logo.png.';
    if (typeof raw !== 'string' || raw.trim() === '') throw toError('E_SANDBOX', 'The path must be a non-empty string.', where);
    const trimmed = raw.trim();
    if (trimmed.includes('\0') || /%00/i.test(trimmed) || /[\r\n]/.test(trimmed)) throw toError('E_SANDBOX', 'The path is not usable.', 'Use a plain file path.');
    if (trimmed.split(/[\\/]/).includes('..')) throw toError('E_SANDBOX', 'The path contains "..".', where);
    const resolved = this.absolute(trimmed);
    const canonical = canonicalizeForAsset(resolved);
    const root = this.roots.find((r) => canonical === r || isPathInsideDir(canonical, r));
    if (!root) throw toError('E_SANDBOX', 'The path is outside the allowed folders.', where);
    return root;
  }

  /** The absolute path for `raw`, or an `E_SANDBOX` error (`E_VALIDATION` for a wrong extension) with a remedy. */
  resolve(raw: unknown): string {
    return this.resolveFile(raw, ['.docx'], 'Use a .docx path relative to the allowed folders, such as report.docx.');
  }

  /** Like `resolve`, for a file with one of `extensions` (for example a Markdown file to import, or a PDF to write). */
  resolveFile(raw: unknown, extensions: readonly string[], where: string): string {
    if (typeof raw !== 'string' || raw.trim() === '') throw toError('E_SANDBOX', 'The path must be a non-empty string.', where);
    const trimmed = raw.trim();
    if (trimmed.includes('\0') || /%00/i.test(trimmed)) throw toError('E_SANDBOX', 'The path contains a null byte.', 'Remove it and retry.');
    if (/[\r\n]/.test(trimmed)) throw toError('E_SANDBOX', 'The path contains a line break.', 'Remove it and retry.');
    if (trimmed.split(/[\\/]/).includes('..')) throw toError('E_SANDBOX', 'The path contains "..".', where);
    // A relative path never depends on where the host process was started; see absolute().
    const resolved = this.absolute(trimmed);
    const canonical = canonicalizeForAsset(resolved);
    const root = this.roots.find((r) => canonical === r || isPathInsideDir(canonical, r));
    if (!root) throw toError('E_SANDBOX', 'The path is outside the allowed folders.', where);
    if (path.relative(root, canonical).split(path.sep).some((segment) => segment.startsWith('.') && segment !== '.')) {
      throw toError('E_SANDBOX', 'The path has a hidden folder or file.', 'Use a path without a name that starts with a dot.');
    }
    const ext = path.extname(resolved).toLowerCase();
    if (!extensions.includes(ext)) {
      throw toError('E_VALIDATION', `The path must end in ${extensions.join(' or ')} (got "${ext || 'none'}").`, `Pass a ${extensions.join(' or ')} file path.`);
    }
    return resolved;
  }

  /**
   * `resolveFile` for a file that will be written. It also refuses a link anywhere between the allowed folder and the file, including a link whose target does
   * not exist (a write would replace the link with a file), as the MCP server and the Python tools do.
   */
  resolveForWrite(raw: unknown, extensions: readonly string[], where: string): string {
    const resolved = this.resolveFile(raw, extensions, where);
    const root = this.roots.find((r) => {
      const canonical = canonicalizeForAsset(resolved);
      return canonical === r || isPathInsideDir(canonical, r);
    });
    // Components below the root, from the root down: the first link is refused.
    const below = root ? path.relative(root, path.resolve(resolved)) : '';
    let current = root ?? '';
    for (const part of below.split(path.sep).filter(Boolean)) {
      current = path.join(current, part);
      let stat: fs.Stats;
      try {
        stat = fs.lstatSync(current);
      } catch {
        break; // the rest does not exist yet
      }
      if (stat.isSymbolicLink()) throw toError('E_SANDBOX', 'The output path goes through a link, which is refused.', 'Remove the link, and write to a plain path inside the allowed folders.');
    }
    return resolved;
  }

  /**
   * The absolute path of `raw`. A relative path is taken from the first allowed folder that holds it, else from the
   * first folder (a new file). So the relative paths that results show (see `hide`) can be passed back as they are.
   */
  private absolute(raw: string): string {
    if (path.isAbsolute(raw)) return path.resolve(raw);
    for (const root of this.roots) {
      const candidate = path.resolve(root, raw);
      if (fs.existsSync(candidate)) return candidate;
    }
    return path.resolve(this.roots[0], raw);
  }

  /**
   * Text for the model with the host's folders taken out: a path inside an allowed folder becomes relative to it, and
   * an allowed folder itself becomes ".". An agent learns where files are inside its folders, never where those
   * folders are. Other paths are left; the toolkit redacts them in errors.
   */
  hide(text: string): string {
    // Longest first, so a folder inside another one is taken out whole.
    const roots = [...new Set([...this.roots, ...this.given])].sort((a, b) => b.length - a.length);
    let out = text;
    for (const root of roots) {
      if (out === root) return '.';
      out = out.split(root + path.sep).join('');
    }
    return out;
  }
}
