import * as path from 'path';
import { DocxParser } from '@attentionform/astra-engine/internal';
import { closestNames, isMarkdownTemplateRef, isTemplateFileRef, TEMPLATE_NAMES } from '@attentionform/astra-engine/internal';
import { failHuman } from './errors';
import { macroFlagsUsageError, macroOutputRefusal, macroStripNameRefusal, readDocx } from './io';
import type { GlobalOpts } from './output';
import { usage } from './usage';

/** The flags of `create` and `import` that name the template and what to do with its macros. */
export interface TemplateFlags {
  allowMacros: boolean;
  stripMacros: boolean;
}

/**
 * The refusal for a `--template` value and its macro flags, or null when they fit: a built-in name, or a Word file with the destination named.
 * A value that is neither gets the templates to use and, for a typo, the closest name.
 */
export function templateRefusal(command: 'create' | 'import', template: string, dest: string, flags: TemplateFlags): string | null {
  if (command === 'import' && isMarkdownTemplateRef(template)) {
    return 'import --template takes no Markdown template; use create --template <file.md>, which brings its own Markdown';
  }
  const isFile = isTemplateFileRef(template);
  if (flags.allowMacros && flags.stripMacros) return macroFlagsUsageError();
  if ((flags.allowMacros || flags.stripMacros) && !isFile) {
    return `${command} ${flags.allowMacros ? '--allow-macros' : '--strip-macros'} is for a template file with macros (--template <file>.dotm or .docm); the built-in template "${template}" has none`;
  }
  if (!isFile && !(TEMPLATE_NAMES as readonly string[]).includes(template)) {
    const near = closestNames(template, TEMPLATE_NAMES);
    return `${command} --template must be one of ${TEMPLATE_NAMES.join('|')}, or a Word file (.docx, .dotx, .docm, .dotm)${command === 'create' ? ', or a Markdown template (.md)' : ''} (got "${template}"${near.length > 0 ? `; did you mean "${near[0]}"?` : ''})`;
  }
  if (isFile && path.resolve(template) === path.resolve(dest)) {
    return `${command}: the destination "${path.basename(dest)}" is the template file itself, and a template is only read. Remedy: give another name for the new document`;
  }
  if (isFile && flags.stripMacros) {
    return macroStripNameRefusal(command, dest, 'name the new document with a .docx extension, or use --allow-macros to keep the macro parts in a .docm');
  }
  return null;
}

/** Reads a Word file and makes the new document from it. Returns the parser, or the exit code of the failure that was printed. */
export async function parserFromTemplateFile(
  out: GlobalOpts,
  command: 'create' | 'import',
  template: string,
  dest: string,
  flags: TemplateFlags,
  page: { size?: unknown; orientation?: 'portrait' | 'landscape'; margins?: unknown } | undefined,
  guide?: NonNullable<Parameters<typeof DocxParser.createFromTemplateFile>[1]>['guide'],
): Promise<{ parser: DocxParser } | { exit: number }> {
  let bytes: Buffer;
  try {
    bytes = await readDocx(template);
  } catch (err: unknown) {
    return { exit: failHuman(out, err, { file: template, fallbackCode: 'E_IO', fallbackRemedy: 'check the template path exists and is readable, then retry' }) };
  }
  let parser: DocxParser;
  try {
    parser = DocxParser.createFromTemplateFile(bytes, {
      ...(flags.allowMacros ? { allowMacros: true } : {}),
      ...(flags.stripMacros ? { stripMacros: true } : {}),
      ...(guide === undefined ? {} : { guide }),
      ...(page === undefined ? {} : { page: page as NonNullable<Parameters<typeof DocxParser.createFromTemplateFile>[1]>['page'] }),
    });
  } catch (err: unknown) {
    return { exit: failHuman(out, err, { file: template, fallbackCode: 'E_VALIDATION', fallbackRemedy: 'the template must be a Word document; add --strip-macros or --allow-macros when it holds macros' }) };
  }
  const refusal = macroOutputRefusal(command, dest, parser.getMacroParts(), false);
  if (refusal !== null) return { exit: usage(out, refusal) };
  return { parser };
}


