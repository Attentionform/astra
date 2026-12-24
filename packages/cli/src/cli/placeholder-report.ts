import { DocxParser } from '@attentionform/astra-engine/internal';
import { listPicturePlaces, listPlaceholders, type PlaceholderHit } from '@attentionform/astra-engine/internal';
import { CLI_NAME, printStderr } from './output';

/**
 * The placeholders of a file as it was written, with the targets that `batch` takes on that file. They are read from the written bytes,
 * not from the session: a table's number can change when the file is read again, and the caller edits the file.
 */
export async function placeholdersOfWritten(buffer: Buffer, options?: ConstructorParameters<typeof DocxParser>[1]): Promise<PlaceholderHit[]> {
  const parser = new DocxParser(buffer, options);
  const ast = await parser.getAST();
  // A picture place that still holds the sample is left to fill as well.
  const pictures = listPicturePlaces(parser, ast)
    .filter((p) => p.sample)
    .map((p) => ({ text: `${p.slot} picture`, ...(p.target !== undefined ? { target: p.target } : {}), part: p.part, kind: 'picture', slot: p.slot }));
  return [...listPlaceholders(parser, ast), ...pictures];
}

const SHOWN = 5;

/** One line on stderr that says how many placeholders are left and which, so that a person sees them without reading the JSON. */
export function notePlaceholders(list: readonly PlaceholderHit[]): void {
  if (list.length === 0) return;
  // A label that is in several places is named once, with the number of places.
  const places = new Map<string, number>();
  for (const p of list) places.set(p.text, (places.get(p.text) ?? 0) + 1);
  const names = [...places].map(([text, times]) => `${text.length > 40 ? `${text.slice(0, 39)}…` : text}${times > 1 ? ` (${times} places)` : ''}`);
  const more = names.length > SHOWN ? `, and ${names.length - SHOWN} more` : '';
  const shown = names.slice(0, SHOWN);
  printStderr(
    `${CLI_NAME}: NOTE: ${list.length} placeholder${list.length === 1 ? ' is' : 's are'} left to fill: ${shown.join(', ')}${more}. ` +
      `Fill them with ${CLI_NAME} fill <file> --set "name=value"${list.some((p) => p.kind === 'picture') ? ' (a picture with --set-image name=file)' : ''}; ${CLI_NAME} fill <file> lists the names.`,
  );
}
