/** Reads a Markdown template from a file, and resolves what its front matter names against the folder that the file is in. */
import { folderRemedy } from '../sandbox/extra-roots';
import * as fs from 'fs';
import * as path from 'path';
import { toError } from '../errors';
import { TEMPLATE_NAMES } from '../ooxml/new-document-parts';
import { resolveStyleGuide } from '../style-guide/resolve';
import type { StyleGuideConfig } from '../style-guide/types';
import { isTemplateFileRef } from '../templates/custom-template';
import { readMarkdownTemplate, type MarkdownTemplate } from './markdown-template';

/** A template file longer than this is not a document outline. */
const MAX_BYTES = 2_000_000;

export function isMarkdownTemplateRef(value: string): boolean {
  return /\.(md|markdown)$/i.test(value.trim());
}

export interface LoadedMarkdownTemplate extends MarkdownTemplate {
  /** The folder of the file: images and charts that the body names are read from it. */
  folder: string;
  /** A built-in name, or the absolute path of the Word file that `template:` names; `blank` when it names none. */
  template: string;
}

/**
 * A template can come from someone else, so a file that it names is read only from its own folder or from a folder that the caller allows, the
 * same rule as for its images. Otherwise a template could copy any document of this computer into the new one.
 */
function namedFile(file: string, folder: string, named: string, roots: readonly string[]): string {
  const at = path.resolve(folder, named);
  // A file that is not there yet is judged by the real folder it would be in, so that the reader can say it is missing.
  const real = (p: string): string => (fs.existsSync(p) ? fs.realpathSync(p) : path.dirname(p) === p ? p : path.join(real(path.dirname(p)), path.basename(p)));
  const inside = [folder, ...roots].some((root) => {
    const rest = path.relative(real(path.resolve(root)), real(at));
    return rest !== '' && !rest.startsWith(`..${path.sep}`) && rest !== '..' && !path.isAbsolute(rest);
  });
  if (!inside) {
    throw toError('E_SANDBOX', `the Markdown template "${path.basename(file)}" names "${named}", which is outside its folder`, folderRemedy('keep the file next to the template, or allow its folder (--allowed-dir).'));
  }
  return at;
}

export function loadMarkdownTemplate(
  file: string,
  variables: Readonly<Record<string, string>> = {},
  roots: readonly string[] = [],
  options: { dollarMath?: boolean } = {},
): LoadedMarkdownTemplate {
  const at = path.resolve(file);
  if (fs.statSync(at).size > MAX_BYTES) throw toError('E_QUOTA', `the Markdown template "${path.basename(at)}" is larger than 2 MB`, 'split it, or compose the Markdown into a new document instead.');
  const read = readMarkdownTemplate(fs.readFileSync(at, 'utf8'), variables, options);
  const folder = path.dirname(at);
  const base = read.template ?? 'blank';
  const baseIsFile = isTemplateFileRef(base);
  if (isMarkdownTemplateRef(base) || (!baseIsFile && !(TEMPLATE_NAMES as readonly string[]).includes(base))) {
    throw toError(
      'E_VALIDATION',
      `the Markdown template "${path.basename(at)}" names template "${base}", which is not one it can be built on`,
      `write "template:" as one of ${TEMPLATE_NAMES.join(', ')}, or the path of a Word file (.docx, .dotx, .docm, .dotm).`,
    );
  }
  const guide = read.styleGuide;
  return {
    ...read,
    folder,
    template: baseIsFile ? namedFile(at, folder, base, roots) : base,
    // A guide name (corporate, legal) stays a name; a path is read from the folder of the template.
    ...(guide && (/[\\/]/.test(guide) || /\.md$/i.test(guide)) ? { styleGuide: namedFile(at, folder, guide, roots) } : {}),
  };
}

/** The look that a template's `style-guide:` asks for. The file, when it is one, was checked by `loadMarkdownTemplate`. */
export function guideOfTemplate(loaded: LoadedMarkdownTemplate): StyleGuideConfig | 'legacy' | undefined {
  const ref = loaded.styleGuide;
  if (ref === undefined || ref === 'legacy') return ref;
  return resolveStyleGuide(ref, /[\\/]/.test(ref) ? { allowedDir: path.dirname(ref) } : undefined).config;
}
