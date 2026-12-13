import { DocxParser } from '@attentionform/astra-engine';
import { searchDocument, SEARCH_MAX_LIMIT } from '@attentionform/astra-engine/search';
import { EXIT_OK, type GlobalOpts, print, printJson } from './output';
import { failHuman } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { macroFlagsUsageError, macroOptsFromFlags, readDocx } from './io';

const SEARCH_VALUE_FLAGS = ['--limit', '--offset', '--section', '--scope'] as const;

export async function cmdSearch(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'search');
  let file: string | undefined;
  let query: string | undefined;
  const values: Record<string, string> = {};
  let regex = false;
  let caseSensitive = false;
  let includeDeleted = false;
  let allowMacros = false;
  let stripMacros = false;
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if ((SEARCH_VALUE_FLAGS as readonly string[]).includes(a)) {
      const next = args[i + 1];
      if (next === undefined || next.length === 0 || next.startsWith('-')) return usage(out, `search ${a} requires a value`);
      values[a] = args[++i];
    }
    else if (a === '--regex') regex = true;
    else if (a === '--case-sensitive') caseSensitive = true;
    else if (a === '--include-deleted') includeDeleted = true;
    else if (a === '--allow-macros') allowMacros = true;
    else if (a === '--strip-macros') stripMacros = true;
    else if (a.startsWith('--')) return usage(out, `search: unknown flag "${a}"`);
    else if (!file) file = a;
    else if (!query) query = a;
    else return usage(out, 'search takes exactly <docx> <query>');
  }
  if (!file || !query) return usage(out, 'search requires <docx> <query>');
  if (allowMacros && stripMacros) return usage(out, macroFlagsUsageError());
  const integer = (flag: string, min: number, max: number, fallback: number): number | string => {
    const raw = values[flag];
    if (raw === undefined) return fallback;
    const n = Number(raw);
    return Number.isInteger(n) && n >= min && n <= max ? n : `search ${flag} must be an integer ${min}..${max}`;
  };
  const limit = integer('--limit', 1, SEARCH_MAX_LIMIT, 20);
  if (typeof limit === 'string') return usage(out, limit);
  const offset = integer('--offset', 0, Number.MAX_SAFE_INTEGER, 0);
  if (typeof offset === 'string') return usage(out, offset);
  const scope = values['--scope'];
  if (scope !== undefined && scope !== 'body' && scope !== 'comments' && scope !== 'all') return usage(out, 'search --scope must be body, comments or all');
  let buf: Buffer;
  try {
    buf = await readDocx(file);
  } catch (err: unknown) {
    return failHuman(out, err, { file, fallbackCode: 'E_IO' });
  }
  try {
    // One engine search for every surface: the ids are the ones `inspect` and `batch` use, and a table hit names its cell.
    const parser = new DocxParser(buf, macroOptsFromFlags({ allowMacros, stripMacros }));
    const ast = await parser.getAST();
    const result = await searchDocument(parser, ast, query, { regex, caseSensitive, includeDeleted, section: values['--section'], scope, offset, limit });
    const hits = result.hits.map((h) => ({ ...h, id: h.commentId !== undefined ? `comment:${h.commentId}` : h.nodeId }));
    for (const h of hits) {
      const where = h.id ?? (h.paragraphId ? `${h.part}#${h.paragraphId}` : h.part);
      // A note and a table inside a table are edited by the id of the paragraph, which the node id does not say.
      const tags = [h.cell ? `cell: ${h.cell}` : '', h.id !== undefined && h.paragraphId ? `paragraph: ${h.paragraphId}` : '', h.revision ?? '', h.headingPath.length > 0 ? `in: ${h.headingPath.join(' > ')}` : '', h.id === undefined || h.part !== 'word/document.xml' ? h.kind : ''].filter(Boolean);
      print(out, `${where} ${h.preview.replace(/\s+/g, ' ')}${tags.map((t) => ` [${t}]`).join('')}`);
    }
    // `--limit` cuts the list, not the count: say how many there are, so a cut list is not read as the whole.
    const shown = offset + hits.length;
    if (result.total > shown || offset > 0) {
      const next = result.nextOffset !== undefined ? `; --offset ${result.nextOffset} shows the next ones` : '';
      print(out, `${hits.length} of ${result.total} matches (from ${offset + 1})${next}`);
    } else {
      print(out, hits.length === 1 ? '1 match' : `${hits.length} matches`);
    }
    printJson(out, { ok: true, file, query, count: hits.length, total: result.total, offset, ...(result.nextOffset !== undefined ? { nextOffset: result.nextOffset } : {}), hits });
    return EXIT_OK;
  } catch (err: unknown) {
    return failHuman(out, err, { file, fallbackCode: 'E_VALIDATION' });
  }
}
