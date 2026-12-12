/** Puts the values of a Markdown file's front matter into the placeholders of the document: the cover fields, and any placeholder by name. */
import type { DocumentAST } from '../ast';
import { CorePropertiesManipulator } from '../manipulators/core-properties';
import type { Operation } from '../operation-schema';
import { listPlaceholders, placeholdersCalled, type PlaceholderHit } from '../placeholders';
import type { DocxParser } from '../parser';

/** The names that front matter has for the cover fields, with the placeholder names each one stands for in the built-in templates. */
const COVER_FIELDS: Record<string, readonly string[]> = {
  client: ['client', 'client name'],
  author: ['author', 'author names', 'author name', 'sender', 'your name', 'your business name', 'owner'],
};
/** A letter or a proposal has a second date, at the signature: only the first one, at the top, takes the date of the front matter. */
const FIRST_PLACE_ONLY = new Set(['date']);

export interface FrontMatterFill {
  operations: Operation[];
  /** The names that no placeholder of this document answers to. */
  unused: string[];
}

export function frontMatterFill(parser: DocxParser, ast: DocumentAST, values: ReadonlyMap<string, string>): FrontMatterFill {
  const hits = listPlaceholders(parser, ast);
  const operations = new Map<string, Operation>();
  const unused: string[] = [];
  for (const [name, value] of values) {
    if (value === '') continue;
    let found: PlaceholderHit[] = (COVER_FIELDS[name] ?? [name]).flatMap((label) => placeholdersCalled(hits, label)).filter((hit) => hit.target !== undefined);
    if (FIRST_PLACE_ONLY.has(name)) found = found.slice(0, 1);
    // The title is also the title of the file, so it is used even where no page shows it.
    if (found.length === 0 && name !== 'title') unused.push(name);
    for (const hit of found) operations.set(`${hit.target}\n${hit.text}`, { action: 'replace', target: hit.target, find: hit.text, text: value, all: true } as Operation);
  }
  const title = values.get('title');
  const author = values.get('author');
  if (title || author) {
    new CorePropertiesManipulator(ast, parser.getZipAdapter()).update({ ...(title ? { title } : {}), ...(author ? { creator: author, lastModifiedBy: author } : {}) });
  }
  return { operations: [...operations.values()], unused };
}
