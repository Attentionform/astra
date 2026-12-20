/**
 * Guard for writing back to a file that a session holds open. ASTra remembers the sha256 of the bytes it last read from or wrote to the file;
 * before it writes again it compares them with what is on disk now, so a change made by another program, person or agent is not lost silently.
 * The file is not locked: a change that lands between this check and the write is not seen.
 */
import { createHash } from 'node:crypto';
import { promises as fsp } from 'node:fs';
import path from 'node:path';

/**
 * Whether two resolved paths name one file: the same text, or the same file on disk (another letter case on macOS and Windows, a symlink or a
 * hard link). A path that does not exist names no file.
 */
export async function isSameFile(a: string, b: string): Promise<boolean> {
  if (a === b) return true;
  try {
    const [x, y] = await Promise.all([fsp.stat(a, { bigint: true }), fsp.stat(b, { bigint: true })]);
    return x.ino !== 0n && x.ino === y.ino && x.dev === y.dev;
  } catch {
    return false;
  }
}

export async function assertFileUnchanged(file: string, lastSha256: string | undefined, operation: string, remedy: string): Promise<void> {
  if (!lastSha256) return;
  let bytes: Buffer;
  try {
    bytes = await fsp.readFile(file);
  } catch (err) {
    // A file that is gone has nothing to lose. Any other read failure is left to the write, which reports it.
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return;
    throw err;
  }
  if (createHash('sha256').update(bytes).digest('hex') === lastSha256) return;
  throw Object.assign(
    new Error(
      `E_CONFLICT: ${operation}: "${path.basename(file)}" changed on disk after this document opened or last saved it. Writing would lose that change, so nothing was written.`,
    ),
    { code: 'E_CONFLICT', remedy },
  );
}
