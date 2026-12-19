/**
 * `astra replace`, `astra append` and `astra fill`: the common edits without an ops file. Each one reads the document, turns what was asked into the
 * operations of `batch`, and runs them there, so the checks, the rollback, `--dry-run` and the history are the same.
 */
import { readFileSync } from 'fs';
import { collectUnits, headingOfNode, inNestedTable, listPicturePlaces, listPlaceholders, picturesCalled, placeholderName, placeholdersCalled, planFill, visibleText, type PicturePlace, type PictureSource } from '@attentionform/astra-engine/internal';
import type { DocumentAST, DocxParser, PlaceholderHit } from '@attentionform/astra-engine';
import { cmdBatch, type BatchVerb, type OpsFile } from './batch-cmd';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';

/** The flags of `batch` that a verb passes on. */
const PASSED_SWITCHES = ['--dry-run', '--no-history', '--force', '--backup', '--allow-macros', '--strip-macros'];
const PASSED_VALUES = ['--out', '--author'];

interface VerbArgs {
  words: string[];
  passed: string[];
  values: Record<string, string[]>;
  switches: Set<string>;
}

/** Splits the arguments into the words of the verb, its own flags and the flags that `batch` takes. A word after `--` is never a flag. */
function readArgs(verb: string, args: string[], own: { values?: string[]; switches?: string[] }): VerbArgs | string {
  const found: VerbArgs = { words: [], passed: [], values: {}, switches: new Set() };
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--') {
      found.words.push(...args.slice(i + 1));
      break;
    }
    if (!a.startsWith('--')) {
      found.words.push(a);
      continue;
    }
    const eq = a.indexOf('=');
    const flag = eq === -1 ? a : a.slice(0, eq);
    if (own.values?.includes(flag) || PASSED_VALUES.includes(flag)) {
      const value = eq === -1 ? args[++i] : a.slice(eq + 1);
      if (value === undefined || value === '' || (eq === -1 && value.startsWith('--'))) return `${verb} ${flag} requires a value`;
      if (PASSED_VALUES.includes(flag)) found.passed.push(flag, value);
      else (found.values[flag] ??= []).push(value);
    } else if (own.switches?.includes(a)) found.switches.add(a);
    else if (PASSED_SWITCHES.includes(flag)) found.passed.push(a);
    else return `${verb}: unknown flag "${a}"`;
  }
  return found;
}

const refuse = (out: GlobalOpts, message: string, remedy: string): number => failWithCode(out, `E_VALIDATION: ${message}`, 'E_VALIDATION', undefined, remedy, message);

/** Runs the verb through `batch`; all operations of one command are one change: all of them apply or none does. */
const throughBatch = (out: GlobalOpts, file: string, passed: string[], name: string, build: (parser: DocxParser, ast: DocumentAST) => OpsFile | number): Promise<number> => {
  return cmdBatch(out, [file, ...passed], { name, build });
};

const clip = (text: string): string => (text.length > 70 ? `${text.slice(0, 69)}…` : text);

export async function cmdReplace(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'replace');
  const read = readArgs('replace', args, { switches: ['--all', '--track-changes'] });
  if (typeof read === 'string') return usage(out, read);
  const [file, find, text, ...rest] = read.words;
  if (!file || !find || text === undefined || rest.length > 0) return usage(out, 'replace takes <docx> "old text" "new text"');
  const verb: BatchVerb = { name: 'replace', build: (parser, ast) => {
    const places = new Map<string, { kind: string; text: string; count: number }>();
    for (const unit of collectUnits(parser, ast, { scope: 'body', includeDeleted: false })) {
      if (!unit.source) continue;
      const words = visibleText(unit.source);
      const count = words.split(find).length - 1;
      if (count === 0) continue;
      // A note and a table inside a table have no cell address: the paragraph is named by its id, as in a header or footer.
      const byId = ['header', 'footer', 'footnote', 'endnote'].includes(unit.kind) || inNestedTable(unit.source);
      const target = byId ? unit.paragraphId : unit.cell ?? unit.nodeId;
      if (!target || !['paragraph', 'cell', 'header', 'footer', 'footnote', 'endnote'].includes(unit.kind)) continue;
      const place = places.get(target);
      if (place) place.count += count;
      else places.set(target, { kind: unit.kind, text: words, count });
    }
    const total = [...places.values()].reduce((n, p) => n + p.count, 0);
    if (total === 0) {
      return refuse(out, `"${find}" was not found (capitals count).`, `look for it with \`${CLI_NAME} search <docx> <text>\`, which ignores capitals`);
    }
    if (total > 1 && !read.switches.has('--all')) {
      const list = [...places].slice(0, 10).map(([target, p]) => `  ${target} [${p.kind}${p.count > 1 ? `, ${p.count} times` : ''}] ${clip(p.text)}`);
      if (places.size > 10) list.push(`  and ${places.size - 10} more places`);
      printStderr(list.join('\n'));
      return refuse(out, `${total} matches of "${find}" (in ${[...places.keys()].slice(0, 10).join(', ')}${places.size > 10 ? ', …' : ''}), so it is not clear which to replace.`, 'pass --all to replace every match, or a longer piece of text that occurs once');
    }
    const track = read.switches.has('--track-changes') ? { trackChanges: true } : {};
    if (places.size > 1) {
      verb.replacedSummary = `Replaced ${total} occurrence${total === 1 ? '' : 's'} of '${find}' in ${places.size} places.`;
    }
    return { sequential: true, operations: [...places.keys()].map((target) => ({ action: 'replace', target, find, text, all: true, ...track })) };
  } };
  return cmdBatch(out, [file, ...read.passed], verb);
}

const styleOf = (node: DocumentAST['sections'][number]['nodes'][number]): string | null => {
  const xml = node.xml as Element | undefined;
  return node.type === 'paragraph' ? xml?.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') ?? null : null;
};

/** A paragraph that shows nothing: no text, picture, object or equation. */
function isBlank(node: DocumentAST['sections'][number]['nodes'][number]): boolean {
  const xml = node.xml as Element | undefined;
  return node.type === 'paragraph' && node.metadata.text.trim() === '' && !!xml && !['w:drawing', 'w:pict', 'w:object', 'm:oMath'].some((tag) => xml.getElementsByTagName(tag).length > 0);
}

export async function cmdAppend(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'append');
  const read = readArgs('append', args, { values: ['--after'], switches: ['--track-changes'] });
  if (typeof read === 'string') return usage(out, read);
  const [file, text, ...rest] = read.words;
  const after = read.values['--after'];
  if (!file || text === undefined || rest.length > 0) return usage(out, 'append takes <docx> "text"');
  if (after && after.length > 1) return usage(out, 'append takes one --after');
  return throughBatch(out, file, read.passed, 'append', (_parser, ast) => {
    const paragraph = { action: 'insert', type: 'paragraph', position: 'after', text, ...(read.switches.has('--track-changes') ? { trackChanges: true } : {}) };
    const nodes = ast.sections.flatMap((s) => s.nodes);
    // The templates write their running text in Body Text: what is added after such a paragraph looks like it.
    const styled = (from: number, to: number) => {
      for (let i = to; i >= from; i--) if (styleOf(nodes[i]) === 'BodyText') return { ...paragraph, params: { style: 'BodyText' } };
      return paragraph;
    };
    if (!after) return { operations: [{ ...styled(0, nodes.length - 1), anchor: 'end' }] };
    const headings = nodes.flatMap((node, index) => {
      const heading = node.type === 'paragraph' ? headingOfNode(node) : null;
      return heading && node.metadata.text.trim() !== '' ? [{ index, level: heading.level, text: node.metadata.text.trim(), id: node.id }] : [];
    });
    const wanted = after[0].trim().toLowerCase();
    const found = headings.filter((h) => h.text.toLowerCase() === wanted);
    if (found.length === 0) {
      return refuse(out, `no heading reads "${after[0]}".`, headings.length > 0 ? `the headings are: ${headings.map((h) => `"${h.text}"`).join(', ')}` : 'the document has no headings; leave --after out to add at the end');
    }
    if (found.length > 1) {
      return refuse(out, `${found.length} headings read "${after[0]}" (${found.map((h) => h.id).join(', ')}).`, `insert with \`${CLI_NAME} batch\` and the id of the paragraph to add after`);
    }
    // The section of a heading ends before the next heading of its level or a higher one.
    const next = headings.find((h) => h.index > found[0].index && h.level <= found[0].level);
    // Empty paragraphs and page breaks that close the section stay after what is added.
    let last = next ? next.index - 1 : nodes.length - 1;
    while (last > found[0].index && isBlank(nodes[last])) last -= 1;
    return { operations: [{ ...styled(found[0].index, last), anchor: !next && last === nodes.length - 1 ? 'end' : nodes[last].id }] };
  });
}

function describePlaceholders(hits: PlaceholderHit[], pictures: PicturePlace[] = []): string[] {
  const slots = new Map<string, PicturePlace[]>();
  for (const place of pictures) slots.set(place.slot, [...(slots.get(place.slot) ?? []), place]);
  const pictureLines = [...slots].map(([slot, places]) =>
    `  --set-image ${slot}=<file>  ${places.every((p) => p.sample) ? 'sample picture' : 'a picture, to replace'}${places.length > 1 ? ` (${places.length} places, or name@place for one)` : ''}`);
  // One line for each name: places with the same label share a name unless a person gave them their own.
  const counts = new Map<string, { hit: PlaceholderHit; count: number }>();
  for (const hit of hits) {
    const name = placeholderName(hits, hit);
    const seen = counts.get(name);
    if (seen) seen.count += 1;
    else counts.set(name, { hit, count: 1 });
  }
  return [...[...counts].map(
    ([name, { hit, count }]) => `  --set "${name}=…"  ${clip(hit.text)}${count > 1 ? ` (${count} places: --all, or name@place for one)` : ''}`,
  ), ...pictureLines];
}

/** True when a name stands for no placeholder, which is when the list of placeholders helps. */
const placeholdersMissing = (hits: PlaceholderHit[], pictures: PicturePlace[], named: ReadonlyMap<string, unknown>): boolean =>
  [...named.keys()].some((name) => placeholdersCalled(hits, name).length === 0 && picturesCalled(pictures, name).length === 0);

export async function cmdFill(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'fill');
  const read = readArgs('fill', args, { values: ['--set', '--set-image'], switches: ['--all', '--track-changes'] });
  if (typeof read === 'string') return usage(out, read);
  const [file, ...rest] = read.words;
  if (!file || rest.length > 0) return usage(out, 'fill takes <docx> and --set name=value');
  const sets: { name: string; value: string | PictureSource }[] = [];
  for (const raw of read.values['--set'] ?? []) {
    const eq = raw.indexOf('=');
    if (eq < 1) return usage(out, `fill --set takes name=value, not "${raw}"`);
    sets.push({ name: raw.slice(0, eq).trim(), value: raw.slice(eq + 1) });
  }
  // A picture named on the command line is read wherever it is: the person typed its path. Its bytes go into the operation.
  for (const raw of read.values['--set-image'] ?? []) {
    const eq = raw.indexOf('=');
    if (eq < 1 || eq === raw.length - 1) return usage(out, `fill --set-image takes name=file, not "${raw}"`);
    const path = raw.slice(eq + 1);
    try {
      sets.push({ name: raw.slice(0, eq).trim(), value: { fileData: readFileSync(path).toString('base64') } });
    } catch (err) {
      return refuse(out, `cannot read the picture "${path}": ${(err as NodeJS.ErrnoException).code ?? (err as Error).message}.`, 'give the path of a png, jpg, gif, webp, bmp, tiff or svg file');
    }
  }
  return throughBatch(out, file, read.passed, 'fill', (parser, ast) => {
    const hits = listPlaceholders(parser, ast);
    const pictures = listPicturePlaces(parser, ast);
    if (sets.length === 0) {
      const nothing = hits.length === 0 && pictures.length === 0;
      print(out, nothing ? `${file} has no placeholders left.` : `Placeholders in ${file}:\n${describePlaceholders(hits, pictures).join('\n')}`);
      printJson(out, { ok: true, command: 'fill', file, placeholders: hits, ...(pictures.length > 0 ? { pictures } : {}) });
      return EXIT_OK;
    }
    const named = new Map<string, string | PictureSource>();
    for (const { name, value } of sets) {
      if (named.has(name)) return refuse(out, `"${name}" is set twice.`, 'set it once');
      named.set(name, value);
    }
    // The names are checked here as the fill operation checks them, so that a refusal speaks of the command line and shows what there is.
    try {
      planFill(hits, [...named], read.switches.has('--all'), { all: '--all', picture: 'it as --set-image name=<file>' }, pictures);
    } catch (err) {
      const { message, remedy } = err as Error & { remedy?: string };
      if (hits.length + pictures.length > 0 && placeholdersMissing(hits, pictures, named)) printStderr(`Placeholders in ${file}:\n${describePlaceholders(hits, pictures).join('\n')}`);
      return refuse(out, `${message.replace(/^E_VALIDATION: /, '').split(' Remedy:')[0]}.`, remedy ?? `run \`${CLI_NAME} fill <docx>\` to see the placeholders`);
    }
    return { operations: [{ action: 'fill', values: Object.fromEntries(named), ...(read.switches.has('--all') ? { all: true } : {}), ...(read.switches.has('--track-changes') ? { trackChanges: true } : {}) }] };
  });
}
