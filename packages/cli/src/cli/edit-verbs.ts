/**
 * `astra replace`, `astra append` and `astra fill`: the common edits without an ops file. Each one reads the document, turns what was asked into the
 * operations of `batch`, and runs them there, so the checks, the rollback, `--dry-run` and the history are the same.
 */
import { collectUnits, headingOfNode, inNestedTable, listPlaceholders, visibleText } from '@attentionform/astra-engine/internal';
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
  const verb: BatchVerb = { name, build };
  return cmdBatch(out, [file, ...passed], verb);
};

const clip = (text: string): string => (text.length > 70 ? `${text.slice(0, 69)}…` : text);

export async function cmdReplace(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'replace');
  const read = readArgs('replace', args, { switches: ['--all', '--track-changes'] });
  if (typeof read === 'string') return usage(out, read);
  const [file, find, text, ...rest] = read.words;
  if (!file || !find || text === undefined || rest.length > 0) return usage(out, 'replace takes <docx> "old text" "new text"');
  return throughBatch(out, file, read.passed, 'replace', (parser, ast) => {
    const places = new Map<string, { kind: string; text: string; count: number }>();
    let inNotes = 0;
    let inNested = 0;
    for (const unit of collectUnits(parser, ast, { scope: 'body', includeDeleted: false })) {
      if (!unit.source) continue;
      const words = visibleText(unit.source);
      const count = words.split(find).length - 1;
      if (count === 0) continue;
      if (unit.kind === 'footnote' || unit.kind === 'endnote') {
        inNotes += count;
        continue;
      }
      if (inNestedTable(unit.source)) {
        inNested += count;
        continue;
      }
      const target = unit.cell ?? (unit.kind === 'header' || unit.kind === 'footer' ? unit.paragraphId : unit.nodeId);
      if (!target || !['paragraph', 'cell', 'header', 'footer'].includes(unit.kind)) continue;
      const place = places.get(target);
      if (place) place.count += count;
      else places.set(target, { kind: unit.kind, text: words, count });
    }
    const total = [...places.values()].reduce((n, p) => n + p.count, 0);
    const notes = [
      inNotes > 0 ? ` ${inNotes} in footnotes or endnotes, which replace does not reach.` : '',
      inNested > 0 ? ` ${inNested} in a table inside a table, which replace does not reach.` : '',
    ].join('');
    if (total === 0) {
      return refuse(out, `"${find}" was not found (capitals count).${notes}`, `look for it with \`${CLI_NAME} search <docx> <text>\`, which ignores capitals`);
    }
    if (total > 1 && !read.switches.has('--all')) {
      const list = [...places].slice(0, 10).map(([target, p]) => `  ${target} [${p.kind}${p.count > 1 ? `, ${p.count} times` : ''}] ${clip(p.text)}`);
      if (places.size > 10) list.push(`  and ${places.size - 10} more places`);
      printStderr(list.join('\n'));
      return refuse(out, `${total} matches of "${find}" (in ${[...places.keys()].slice(0, 10).join(', ')}${places.size > 10 ? ', …' : ''}), so it is not clear which to replace.`, 'pass --all to replace every match, or a longer piece of text that occurs once');
    }
    if (notes !== '') print(out, `NOTE:${notes}`);
    const track = read.switches.has('--track-changes') ? { trackChanges: true } : {};
    return { sequential: true, operations: [...places.keys()].map((target) => ({ action: 'replace', target, find, text, all: true, ...track })) };
  });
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

/** The label of a placeholder without its brackets, and its first words: `[Client or audience]` is named `client or audience` and `client`. */
function namesOf(hit: PlaceholderHit): { exact: string[]; short: string } {
  const label = hit.text.replace(/^\[|\]$/g, '').trim().toLowerCase();
  return { exact: [label, ...(hit.slot ? [hit.slot.toLowerCase()] : [])], short: label.split(/[:,·]| or /)[0].trim() };
}

/**
 * The placeholders that a name stands for: those whose slot or whole label it is, or else those whose first words it is. `name@target` is the one of
 * them at that paragraph or table cell.
 */
function called(hits: PlaceholderHit[], name: string): PlaceholderHit[] {
  const at = /^(.+)@([0-9A-Za-z_:]+)$/.exec(name);
  if (at) {
    const named = called(hits, at[1]).filter((h) => h.target === at[2]);
    if (named.length > 0) return named;
  }
  const wanted = name.toLowerCase().replace(/^\[|\]$/g, '');
  const exact = hits.filter((h) => namesOf(h).exact.includes(wanted));
  return exact.length > 0 ? exact : hits.filter((h) => namesOf(h).short === wanted);
}

/** The shortest way to name this placeholder that names no other text. */
function nameFor(hits: PlaceholderHit[], hit: PlaceholderHit): string {
  const { exact, short } = namesOf(hit);
  const names = [hit.slot, short, exact[0]].filter((n): n is string => !!n);
  return names.find((n) => called(hits, n).every((h) => h.text === hit.text)) ?? exact[0];
}

function describePlaceholders(hits: PlaceholderHit[]): string[] {
  const counts = new Map<string, { hit: PlaceholderHit; count: number }>();
  for (const hit of hits) {
    const seen = counts.get(hit.text);
    if (seen) seen.count += 1;
    else counts.set(hit.text, { hit, count: 1 });
  }
  return [...counts.values()].map(
    ({ hit, count }) => `  --set "${nameFor(hits, hit)}=…"  ${clip(hit.text)}${count > 1 ? ` (${count} places: --all, or name@place for one)` : ''}${hit.target === undefined ? ' (in a note or a table inside a table: fill cannot reach it)' : ''}`,
  );
}

export async function cmdFill(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'fill');
  const read = readArgs('fill', args, { values: ['--set'], switches: ['--all', '--track-changes'] });
  if (typeof read === 'string') return usage(out, read);
  const [file, ...rest] = read.words;
  if (!file || rest.length > 0) return usage(out, 'fill takes <docx> and --set name=value');
  const sets: { name: string; value: string }[] = [];
  for (const raw of read.values['--set'] ?? []) {
    const eq = raw.indexOf('=');
    if (eq < 1) return usage(out, `fill --set takes name=value, not "${raw}"`);
    sets.push({ name: raw.slice(0, eq).trim(), value: raw.slice(eq + 1) });
  }
  return throughBatch(out, file, read.passed, 'fill', (parser, ast) => {
    const hits = listPlaceholders(parser, ast);
    if (sets.length === 0) {
      print(out, hits.length === 0 ? `${file} has no placeholders left.` : `Placeholders in ${file}:\n${describePlaceholders(hits).join('\n')}`);
      printJson(out, { ok: true, command: 'fill', file, placeholders: hits });
      return EXIT_OK;
    }
    // A refusal is one line; the list of what there is goes out before it.
    const there = hits.length === 0 ? 'the document has no placeholders left' : `name one of the placeholders listed above, or run \`${CLI_NAME} fill <docx>\` to see them`;
    const list = (): void => { if (hits.length > 0) printStderr(`Placeholders in ${file}:\n${describePlaceholders(hits).join('\n')}`); };
    const taken = new Map<PlaceholderHit, string>();
    const operations = new Map<string, Record<string, unknown>>();
    for (const { name, value } of sets) {
      const found = called(hits, name);
      if (found.length === 0) {
        list();
        return refuse(out, `no placeholder is called "${name}".`, there);
      }
      const reachable = found.filter((h) => h.target !== undefined);
      if (reachable.length === 0) return refuse(out, `"${name}" is only in a footnote, an endnote or a table inside a table, which fill does not reach.`, 'fill it in a word processor');
      if (reachable.length > 1 && !read.switches.has('--all')) {
        return refuse(out, `"${name}" stands for ${reachable.length} places: ${reachable.map((h) => `${clip(h.text)} at ${h.target}`).join(', ')}.`, `pass --all to give every one of them the same value, or name one place as "${name}@${reachable[0].target}"`);
      }
      for (const hit of reachable) {
        const other = taken.get(hit);
        if (other !== undefined) return refuse(out, `"${other}" and "${name}" name the same placeholder ${hit.text}.`, 'set it once');
        taken.set(hit, name);
        operations.set(`${hit.target}\n${hit.text}`, { action: 'replace', target: hit.target, find: hit.text, text: value, all: true, ...(read.switches.has('--track-changes') ? { trackChanges: true } : {}) });
      }
    }
    return { sequential: true, operations: [...operations.values()] };
  });
}
