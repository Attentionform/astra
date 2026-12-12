import * as fs from 'fs';
import * as path from 'path';
import { resolveStyleGuide } from '@attentionform/astra-engine';
import { isFileGuideRef } from '@attentionform/astra-engine/internal';

/**
 * The folder jail on the command line. A person who names a file in a flag has given consent, so a named file is read wherever it is. The files that a
 * Markdown file references are read from that file's own folder and from --allowed-dir. The MCP server, HTTP server and agent toolkits keep their roots.
 */

/** A `--style-guide` value: a bundled name as it is, or a file that the person named, read from its own folder. A relative name not found in the working folder is looked for in --allowed-dir. */
export function resolveNamedGuide(ref: string, allowedDir?: string): ReturnType<typeof resolveStyleGuide> {
  const value = ref.trim();
  if (!isFileGuideRef(value) || /^[a-z][a-z0-9+.-]+:\/\//i.test(value)) return resolveStyleGuide(ref);
  let file = path.resolve(value);
  if (!fs.existsSync(file) && allowedDir !== undefined && fs.existsSync(path.resolve(allowedDir, value))) file = path.resolve(allowedDir, value);
  // A missing file is reported by the reader, with the path it looked for.
  if (!fs.existsSync(file)) return resolveStyleGuide(file);
  return resolveStyleGuide(file, { allowedDir: path.dirname(fs.realpathSync(file)) });
}

/** Where the images and charts of a Markdown file are looked up: next to the file (not for standard input), then in --allowed-dir. */
export function markdownFolders(markdownPath: string | undefined, allowedDir: string | undefined): { allowedDir?: string; moreAllowedDirs?: string[] } {
  const own = markdownPath === undefined || markdownPath === '-' ? undefined : path.dirname(path.resolve(markdownPath));
  const folders = [own, allowedDir].filter((folder): folder is string => folder !== undefined);
  if (folders.length === 0) return {};
  return { allowedDir: folders[0], ...(folders.length > 1 ? { moreAllowedDirs: folders.slice(1) } : {}) };
}
