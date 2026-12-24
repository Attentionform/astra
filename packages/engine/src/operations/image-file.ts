import fs from 'fs';
import path from 'path';
import { toError } from '../errors';
import { assertNoSvgActiveContent, assertNoXxe, assertNoXxeAdjacent } from '../ooxml/xxe-guard';
import { canonicalizeForAsset, hasUriScheme, isPathInsideDir, expandHomePath } from '../sandbox/paths';

/**
 * Decoded-byte cap for batch `filePath` image reads. Matches the inline
 * `fileData` schema cap (20MB) so both input shapes refuse at the same size.
 */
export const IMAGE_FILE_MAX_BYTES = 20_000_000;

/**
 * Validates a configured `allowedDir` for batch image reads (engine side of
 * the compose asset jail). Returns the canonical directory. Fail-closed:
 * a missing/unusable jail refuses with E_SANDBOX/E_VALIDATION, never a
 * silent grant. Mirrors the compose `resolveAllowedDir` decisions; raises
 * the F42 envelope (`.code`/`.remedy`) instead of markdown-line errors.
 */
export function assertImageAllowedDir(allowedDir: string | undefined): string {
  if (typeof allowedDir !== 'string' || allowedDir.trim().length === 0) {
    throw toError(
      'E_SANDBOX',
      'image filePath needs an allowed directory but none is configured',
      'pass allowedDir pointing at the folder holding the image files ' +
        '(engine OperationEngineOptions or per-batch allowedDir; MCP execute_batch allowedDir; CLI batch --allowed-dir)'
    );
  }
  const trimmed = expandHomePath(allowedDir.trim());
  if (trimmed.includes('\0') || /%00/i.test(trimmed) || trimmed.includes('\n') || trimmed.includes('\r')) {
    throw toError(
      'E_VALIDATION',
      'image allowed directory path is not usable',
      'pass a plain local directory path without null bytes or line breaks'
    );
  }
  let resolved = path.resolve(trimmed);
  let stat: fs.Stats;
  try {
    stat = fs.statSync(resolved);
  } catch (err: unknown) {
    const code = (err as { code?: string } | undefined)?.code;
    if (code !== 'ENOENT' && code !== 'ENOTDIR') throw err;
    throw toError(
      'E_VALIDATION',
      'image allowed directory does not exist',
      'pass an existing local directory that holds the image files'
    );
  }
  if (!stat.isDirectory()) {
    throw toError(
      'E_VALIDATION',
      'image allowed directory is not a directory',
      'pass an existing local directory that holds the image files'
    );
  }
  try {
    resolved = fs.realpathSync(resolved);
  } catch { /* keep lexical form */ }
  return resolved;
}

/**
 * Resolves a batch image `filePath` against the session `allowedDir` jail.
 * Refusal decisions mirror the compose `resolveAssetPath` verdicts (outside,
 * traversal, hidden, remote); codes follow the batch contract (outside →
 * E_SANDBOX, missing → E_IO, oversize → E_LIMIT, unusable → E_VALIDATION)
 * in the F42 envelope shape. Returns the canonical absolute path.
 */
export function resolveImageFilePath(allowedDir: string, filePath: string): string {
  const trimmed = expandHomePath(filePath.trim());
  if (trimmed.includes('\0') || /%00/i.test(trimmed) || trimmed.includes('\n') || trimmed.includes('\r')) {
    throw toError(
      'E_VALIDATION',
      'image filePath is not usable',
      'use a plain relative file path inside the allowed directory'
    );
  }
  if (hasUriScheme(trimmed)) {
    throw toError(
      'E_SANDBOX',
      'image filePath points outside the allowed directory',
      `keep image files inside the allowed directory (${allowedDir}) and use a relative path`
    );
  }
  const candidate = path.isAbsolute(trimmed) ? path.resolve(trimmed) : path.resolve(allowedDir, trimmed);
  const canonicalAllowed = canonicalizeForAsset(allowedDir);
  const canonicalCandidate = canonicalizeForAsset(candidate);
  if (!isPathInsideDir(canonicalCandidate, canonicalAllowed) && canonicalCandidate !== canonicalAllowed) {
    throw toError(
      'E_SANDBOX',
      'image filePath points outside the allowed directory',
      `keep image files inside the allowed directory (${canonicalAllowed}) and use a relative path`
    );
  }
  const rel = path.relative(canonicalAllowed, canonicalCandidate);
  const segs = rel.split(path.sep).filter((s) => s && s !== '.' && s !== '..');
  for (const seg of segs) {
    if (seg.startsWith('.')) {
      throw toError(
        'E_SANDBOX',
        'image filePath traverses a hidden path',
        'keep image files in a visible folder inside the allowed directory'
      );
    }
  }
  const base = path.basename(canonicalCandidate);
  if (base.startsWith('.')) {
    throw toError(
      'E_SANDBOX',
      'image filePath uses a hidden file name',
      'rename the file without a leading dot'
    );
  }
  return canonicalCandidate;
}

/**
 * Engine-side hardened read for batch image `filePath` inserts. Extracts the
 * fd-hardened core of the compose asset read (pre-open canonicalization,
 * `O_NOFOLLOW` open, `fstat`-on-fd sizing, post-read containment re-check)
 * with F42-envelope errors instead of markdown-line failures. Returns the
 * raw bytes; the caller decodes them through the shared image decode path
 * exactly as if `fileData` had been passed.
 */
export function readImageFileBytes(filePath: string, allowedDir: string | undefined): Buffer {
  if (typeof filePath !== 'string' || filePath.trim().length === 0) {
    throw toError(
      'E_VALIDATION',
      'image insert needs an image source but filePath is empty',
      'pass filePath pointing at a file inside allowedDir, or fileData with inline base64 image bytes'
    );
  }
  const jail = assertImageAllowedDir(allowedDir);
  const absPath = resolveImageFilePath(jail, filePath.trim());
  const base = path.basename(absPath);
  const canonicalAllowed = canonicalizeForAsset(jail);
  const pre = canonicalizeForAsset(absPath);
  if (pre !== canonicalAllowed && !isPathInsideDir(pre, canonicalAllowed)) {
    throw toError(
      'E_SANDBOX',
      'image filePath points outside the allowed directory',
      `keep image files inside the allowed directory (${canonicalAllowed}) and use a relative path`
    );
  }
  const nofollow = fs.constants.O_NOFOLLOW as number | undefined;
  const flags =
    typeof nofollow === 'number' && nofollow !== 0
      ? (fs.constants.O_RDONLY as number) | nofollow
      : 'r';
  let fd: number | undefined;
  try {
    fd = fs.openSync(pre, flags);
  } catch (err: unknown) {
    const code = (err as { code?: string } | undefined)?.code;
    if (code === 'ENOENT') {
      throw toError(
        'E_IO',
        `image file is missing (${base})`,
        'add the file inside the allowed directory or fix the reference path'
      );
    }
    if (code === 'ELOOP') {
      throw toError(
        'E_SANDBOX',
        `image filePath traverses a symlink (${base})`,
        'point the reference at a regular image file inside the allowed directory'
      );
    }
    throw toError(
      'E_IO',
      `image file cannot be read (${base})`,
      'check the file exists and is readable, then retry'
    );
  }
  try {
    const st = fs.fstatSync(fd as number);
    if (!st.isFile()) {
      throw toError(
        'E_IO',
        `image reference is not a file (${base})`,
        'point the reference at a regular image file'
      );
    }
    if (st.size <= 0) {
      throw toError(
        'E_VALIDATION',
        `image file is empty (${base})`,
        'use a non-empty image file (png, jpg, gif, webp, bmp, tiff, or svg)'
      );
    }
    if (st.size > IMAGE_FILE_MAX_BYTES) {
      throw toError(
        'E_LIMIT',
        `image file is too large (${base}, ${st.size} bytes > ${IMAGE_FILE_MAX_BYTES} cap)`,
        `use an image file under ${IMAGE_FILE_MAX_BYTES} bytes`
      );
    }
    const buf = fs.readFileSync(fd as number);
    if (buf.length > IMAGE_FILE_MAX_BYTES) {
      throw toError(
        'E_LIMIT',
        `image file is too large (${base}, ${buf.length} bytes > ${IMAGE_FILE_MAX_BYTES} cap)`,
        `use an image file under ${IMAGE_FILE_MAX_BYTES} bytes`
      );
    }
    let post = pre;
    try {
      post = fs.realpathSync(absPath);
    } catch {
      /* target vanished mid-read — pre-open verdict stands */
    }
    if (post !== canonicalAllowed && !isPathInsideDir(post, canonicalAllowed)) {
      throw toError(
        'E_SANDBOX',
        'image filePath points outside the allowed directory',
        `keep image files inside the allowed directory (${canonicalAllowed}) and use a relative path`
      );
    }
    return buf;
  } finally {
    try {
      if (fd !== undefined) fs.closeSync(fd);
    } catch {
      /* close must never mask the read verdict */
    }
  }
}

/** P0-1: Detect and validate image format from decoded magic bytes */
export function detectImageFormatFromMagic(buf: Buffer): { ext: string; contentType: string } | null {
  if (buf.length >= 4 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
    return { ext: 'png', contentType: 'image/png' };
  }
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
    return { ext: 'jpeg', contentType: 'image/jpeg' };
  }
  if (buf.length >= 4 && buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x38) {
    return { ext: 'gif', contentType: 'image/gif' };
  }
  if (
    buf.length >= 12 &&
    buf[0] === 0x52 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x46 &&
    buf[8] === 0x57 && buf[9] === 0x45 && buf[10] === 0x42 && buf[11] === 0x50
  ) {
    return { ext: 'webp', contentType: 'image/webp' };
  }
  if (buf.length >= 2 && buf[0] === 0x42 && buf[1] === 0x4d) {
    return { ext: 'bmp', contentType: 'image/bmp' };
  }
  // TIFF: little-endian II*\0 or big-endian MM\0* (Word-accepted raster).
  if (
    buf.length >= 4 &&
    ((buf[0] === 0x49 && buf[1] === 0x49 && buf[2] === 0x2a && buf[3] === 0x00) ||
      (buf[0] === 0x4d && buf[1] === 0x4d && buf[2] === 0x00 && buf[3] === 0x2a))
  ) {
    return { ext: 'tiff', contentType: 'image/tiff' };
  }
  // SVG: leading BOM/whitespace then <svg, or an XML prolog opening onto <svg.
  // XXE-gated at the call site (SVG is XML — <!DOCTYPE/<!ENTITY still throws).
  if (isSvgContent(buf)) {
    return { ext: 'svg', contentType: 'image/svg+xml' };
  }
  return null;
}

/** True when the buffer opens like an SVG document (prolog-tolerant). */
function isSvgContent(buf: Buffer): boolean {
  const head = buf.subarray(0, 1024).toString('latin1').replace(/^\uFEFF/, '').trimStart();
  if (/^<svg[\s>/]/i.test(head)) return true;
  if (/^<\?xml[\s?]/i.test(head) && /<svg[\s>/]/i.test(head.slice(0, 1024))) return true;
  return false;
}

/**
 * Shared bytes-to-format decode for both image insert shapes: inline
 * `fileData` payloads and jailed `filePath` reads land here with raw bytes
 * and proceed identically. Magic-gated (PNG, JPEG, GIF, WebP, BMP, TIFF,
 * SVG); SVG stays XXE-gated. The default remedy preserves the legacy inline
 * message byte-identical; file reads pass the file-oriented remedy.
 */
export function decodeImageBytes(
  imgBuffer: Buffer,
  invalidRemedy = 'Provide image as data: URL or base64 string'
): { ext: string; contentType: string } {
  const magic = detectImageFormatFromMagic(imgBuffer);
  if (!magic) {
    throw toError(
      'E_VALIDATION',
      'Invalid image payload or magic bytes mismatch.',
      invalidRemedy
    );
  }
  if (magic.ext === 'svg') {
    const text = imgBuffer.toString('utf8');
    assertNoXxe(text, 'image SVG payload');
    assertNoXxeAdjacent(text, 'image SVG payload');
    assertNoSvgActiveContent(text, 'image SVG payload');
  }
  return { ext: magic.ext, contentType: magic.contentType };
}
