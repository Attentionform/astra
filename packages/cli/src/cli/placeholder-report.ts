import { DocxParser } from '@attentionform/astra-engine';
import { listPlaceholders, type PlaceholderHit } from '@attentionform/astra-engine/internal';
import { CLI_NAME, printStderr } from './output';

/**
 * The placeholders of a file as it was written, with the targets that `batch` takes on that file. They are read from the written bytes,
 * not from the session: a table's number can change when the file is read again, and the caller edits the file.
 */
export async function placeholdersOfWritten(buffer: Buffer, options?: ConstructorParameters<typeof DocxParser>[1]): Promise<PlaceholderHit[]> {
  const parser = new DocxParser(buffer, options);
  return listPlaceholders(parser, await parser.getAST());
}

const SHOWN = 5;

/** One line on stderr that says how many placeholders are left and which, so that a person sees them without reading the JSON. */
export function notePlaceholders(list: readonly PlaceholderHit[]): void {
  if (list.length === 0) return;
  const shown = list.slice(0, SHOWN).map((p) => (p.text.length > 40 ? `${p.text.slice(0, 39)}…` : p.text));
  const more = list.length > SHOWN ? `, and ${list.length - SHOWN} more` : '';
  printStderr(
    `${CLI_NAME}: NOTE: ${list.length} placeholder${list.length === 1 ? ' is' : 's are'} left to fill: ${shown.join(', ')}${more}. ` +
      'Fill each with batch: replace, with its target and find (--json lists them as placeholdersRemaining).',
  );
}
