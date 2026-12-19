/**
 * The placeholders still in a document: text a template put there for the writer to replace. A built-in template writes each one as a run in
 * the `Placeholder` character style (`[Client or audience]`); Word writes the text of a content control that has no value yet, marked
 * `w:showingPlcHdr` and usually in the `PlaceholderText` style. Ordinary text in brackets is not a placeholder.
 *
 * The listing reads the same units as search (body paragraphs, table cells, headers, footers, footnotes and endnotes), so each entry names the
 * target that an edit takes: the paragraph id, the cell address, or the header or footer paragraph id.
 */
import type { Operation } from './operation-schema';
import type { DocumentAST } from './ast';
import type { DocxParser } from './parser';
import { collectUnits } from './search';
import { toError } from './errors';
import { runText } from './ooxml/paragraph-text';
import { listPicturePlaces, type PicturePlace, type PictureSource } from './operations/picture-place';
import { hasPlaceholderStyle, PLACEHOLDER_STYLES, showsPlaceholder } from './ooxml/placeholder-text';

/** One placeholder that is still in the document. */
export interface PlaceholderHit {
  /** The placeholder text as it reads, such as `[Client or audience]`. Pass it as `find` to `replace`, with `target`. */
  text: string;
  /**
   * What an edit targets to reach it: a paragraph id or a table cell address (`t_3F2A9C1B:r2c3`). A paragraph of a header, footer, footnote,
   * endnote or of a table inside a table is named by its paragraph id. Absent when the paragraph has no id.
   */
  target?: string;
  /** The package part that holds it. */
  part: string;
  /** The kind of unit: `paragraph`, `cell`, `header`, `footer`, `footnote` or `endnote`. */
  kind: string;
  /** The template slot that it is, such as `title`, when it is inside one. */
  slot?: string;
}

const SLOT_PREFIX = 'astra_slot_';

function childElement(parent: Element, tag: string): Element | null {
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && (child as Element).tagName === tag) return child as Element;
  }
  return null;
}

const isPlaceholderRun = (run: Element): boolean => hasPlaceholderStyle(childElement(run, 'w:rPr'));

/** A paragraph that is itself inside a content control showing its placeholder (a block-level control) is placeholder text as a whole. */
function controlAround(p: Element): Element | null {
  for (let node = p.parentNode; node && node.nodeType === 1; node = node.parentNode) {
    if ((node as Element).tagName === 'w:sdt' && showsPlaceholder(node as Element)) return node as Element;
  }
  return null;
}

/**
 * The placeholders of one paragraph, in reading order. Placeholder runs next to each other make one placeholder, unless they belong to
 * different content controls or slots, or the text is several bracketed labels written together (`[Method][Path]`).
 */
export function placeholdersOfParagraph(p: Element, around: Element | null = controlAround(p)): { text: string; slot?: string }[] {
  const out: { text: string; slot?: string }[] = [];
  const openSlots = new Map<string, string>();
  let current: { text: string; slot?: string; control: Element | null } | null = null;
  const close = (): void => {
    if (current && current.text.trim() !== '') {
      const slot = current.slot;
      const labels = /^(?:\s*\[[^[\]]*\])+\s*$/.test(current.text) ? current.text.match(/\[[^[\]]*\]/g)! : [current.text.trim()];
      for (const text of labels) out.push({ text, ...(slot !== undefined ? { slot } : {}) });
    }
    current = null;
  };
  const visit = (node: Element, control: Element | null): void => {
    for (let child = node.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      switch (el.tagName) {
        case 'w:bookmarkStart': {
          const name = el.getAttribute('w:name') ?? '';
          if (name.startsWith(SLOT_PREFIX)) openSlots.set(el.getAttribute('w:id') ?? '', name.slice(SLOT_PREFIX.length));
          break;
        }
        case 'w:bookmarkEnd':
          openSlots.delete(el.getAttribute('w:id') ?? '');
          break;
        // Deleted text, or text a move took away, is not in the document any more. A text box is written twice; the fallback copy is not read.
        case 'w:del':
        case 'w:moveFrom':
        case 'w:pPr':
        case 'mc:Fallback':
          break;
        case 'w:sdt': {
          const content = childElement(el, 'w:sdtContent');
          if (content) visit(content, showsPlaceholder(el) ? el : control);
          break;
        }
        case 'w:r': {
          // A text box inside the run holds paragraphs of its own: they are read in place, apart from the text around them.
          if (el.getElementsByTagName('w:txbxContent').length > 0) {
            close();
            visit(el, control);
            close();
          }
          const text = runText(el);
          if (text === '') break;
          if (control === null && !isPlaceholderRun(el)) {
            close();
            break;
          }
          const slots = [...openSlots.values()];
          const slot = slots.length > 0 ? slots[slots.length - 1] : undefined;
          if (current && current.control === control && current.slot === slot) current.text += text;
          else {
            close();
            current = { text, control, ...(slot !== undefined ? { slot } : {}) };
          }
          break;
        }
        default:
          visit(el, control);
      }
    }
  };
  visit(p, around);
  close();
  return out;
}

/** True for a paragraph of a table that is inside another table: no edit reaches it by a cell address. */
export function inNestedTable(p: Element): boolean {
  let tables = 0;
  for (let node = p.parentNode; node && node.nodeType === 1; node = node.parentNode) if ((node as Element).tagName === 'w:tbl') tables += 1;
  return tables > 1;
}

/** A cheap look for any mark of a placeholder, so that a document without one is not read unit by unit. */
function mayHavePlaceholders(parser: DocxParser, ast: DocumentAST): boolean {
  const first = ast.sections.find((s) => s.nodes.length > 0)?.nodes[0]?.xml as Element | undefined;
  const doc = first?.ownerDocument;
  if (doc) {
    if (doc.getElementsByTagName('w:showingPlcHdr').length > 0) return true;
    const styles = doc.getElementsByTagName('w:rStyle');
    for (let i = 0; i < styles.length; i++) if (PLACEHOLDER_STYLES.has((styles[i] as Element).getAttribute('w:val') ?? '')) return true;
  }
  const zip = parser.getZipAdapter();
  for (const name of zip.entryNames?.() ?? []) {
    if (!/^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)) continue;
    const xml = zip.readTextOrNull(name);
    if (xml && (xml.includes('showingPlcHdr') || /w:rStyle w:val="Placeholder(?:Text)?"/.test(xml))) return true;
  }
  return false;
}

/** The placeholders still in the document, in reading order: the body first, then headers and footers, then notes. */
export function listPlaceholders(parser: DocxParser, ast: DocumentAST): PlaceholderHit[] {
  if (!mayHavePlaceholders(parser, ast)) return [];
  const out: PlaceholderHit[] = [];
  for (const unit of collectUnits(parser, ast, { scope: 'body', includeDeleted: false })) {
    if (!unit.source) continue;
    // A note and a table inside a table have no cell address that an edit takes: the paragraph is named by its id.
    const byId = unit.kind === 'footnote' || unit.kind === 'endnote' || inNestedTable(unit.source);
    const target = byId ? unit.paragraphId : unit.cell ?? unit.paragraphId ?? unit.nodeId;
    for (const found of placeholdersOfParagraph(unit.source)) {
      out.push({ text: found.text, ...(target !== undefined ? { target } : {}), part: unit.part, kind: unit.kind, ...(found.slot !== undefined ? { slot: found.slot } : {}) });
    }
  }
  return out;
}

/** The text without the brackets around all of it: `[Date]` is `Date`, and `Signed by [name]` stays as it is. */
const unbracket = (text: string): string => (/^\[[^[\]]*\]$/.test(text) ? text.slice(1, -1) : text);

/**
 * The names a placeholder answers to. A place that has a name of its own (its slot) answers to that name alone, so that two places with the same
 * label, such as two `[Date]`, are each told apart by their names. A place without one answers to its whole label, or else its first words.
 */
export function placeholderNames(hit: PlaceholderHit): { exact: string[]; short: string } {
  const label = unbracket(hit.text).trim().toLowerCase();
  // A slot is written `recipient_name`; it is also called by its words, `recipient name`, as in front matter.
  if (hit.slot) {
    const slot = hit.slot.toLowerCase();
    return { exact: [...new Set([slot, slot.replace(/[_-]+/g, ' ')])], short: '' };
  }
  return { exact: [label], short: label.split(/[:,·]| or /)[0].trim() };
}

/**
 * The placeholders that a name stands for: those whose slot or whole label it is, or else those whose first words it is. `name@target` is the one of
 * them at that paragraph or table cell.
 */
export function placeholdersCalled(hits: PlaceholderHit[], name: string): PlaceholderHit[] {
  const at = /^(.+)@([0-9A-Za-z_:]+)$/.exec(name);
  if (at) {
    const named = placeholdersCalled(hits, at[1]).filter((h) => h.target === at[2]);
    if (named.length > 0) return named;
  }
  const wanted = unbracket(name.toLowerCase());
  const exact = hits.filter((h) => placeholderNames(h).exact.includes(wanted));
  // A place that has a name of its own is the one that the name means: a paragraph that only says [Date] is not told apart from it by a flag.
  const named = exact.filter((h) => h.slot !== undefined);
  if (named.length > 0) return named;
  return exact.length > 0 ? exact : hits.filter((h) => placeholderNames(h).short === wanted);
}

/** The operations that give every `[name]` in the body the Placeholder style, so that it is listed and `fill` fills it. */
export function placeholderMarkOperations(parser: DocxParser, ast: DocumentAST, names: readonly string[]): Operation[] {
  const operations: Operation[] = [];
  for (const unit of collectUnits(parser, ast, { scope: 'body', includeDeleted: false })) {
    const target = unit.cell ?? unit.paragraphId ?? unit.nodeId;
    if (!target) continue;
    for (const name of names) {
      if (unit.text.includes(`[${name}]`)) operations.push({ action: 'namedStyle', operation: 'apply', styleName: 'Placeholder', target, match: `[${name}]`, matchAll: true, matchCase: true } as Operation);
    }
  }
  return operations;
}

/** One replacement that a `fill` asks for. */
export interface FillStep {
  target: string;
  find: string;
  text: string;
}

/** How the caller says "every place", so that the refusal names what the user can type there. */
export interface FillWording {
  /** `all:true` for operations, `--all` on the command line. */
  all: string;
  /** How a picture is given, when the caller's way is not the operation's. */
  picture?: string;
}

const clipLabel = (text: string): string => (text.length > 40 ? `${text.slice(0, 37)}...` : text);

/** The shortest name of this placeholder that stands for no other text. */
export function placeholderName(hits: PlaceholderHit[], hit: PlaceholderHit): string {
  const { exact, short } = placeholderNames(hit);
  const candidates = [hit.slot, short, exact[0]].filter((n): n is string => !!n);
  return candidates.find((n) => placeholdersCalled(hits, n).every((h) => h.text === hit.text)) ?? exact[0];
}

/** What is left to fill: the names that `fill` takes, each with the number of places it stands for; `places` when asked. */
export interface PlaceholderSummary {
  count: number;
  names: Array<{ name: string; places: number }>;
  places?: Array<{ name: string; text?: string; slot?: string; target?: string; part: string; kind: string; mark?: string; sample?: boolean }>;
}

/**
 * What a reader is told is left in a document: the placeholders, and the picture places that still hold the sample. With `withPlaces`, every
 * picture place is listed, filled or not, since `fill` takes both. Undefined when there is nothing to say.
 */
export function placeholderReport(parser: DocxParser, ast: DocumentAST, withPlaces = false): PlaceholderSummary | undefined {
  const hits = listPlaceholders(parser, ast);
  const pictures = listPicturePlaces(parser, ast);
  if (hits.length === 0 && !pictures.some((p) => p.sample || withPlaces)) return undefined;
  return summarizePlaceholders(hits, withPlaces, pictures);
}

export function summarizePlaceholders(hits: PlaceholderHit[], withPlaces = false, pictures: PicturePlace[] = []): PlaceholderSummary {
  const places = new Map<string, number>();
  const named = hits.map((hit) => ({ hit, name: placeholderName(hits, hit) }));
  for (const { name } of named) places.set(name, (places.get(name) ?? 0) + 1);
  const unfilled = pictures.filter((p) => p.sample);
  for (const { slot } of unfilled) places.set(slot, (places.get(slot) ?? 0) + 1);
  return {
    count: hits.length + unfilled.length,
    names: [...places].map(([name, n]) => ({ name, places: n })),
    ...(withPlaces ? {
      places: [
        ...named.map(({ hit, name }) => ({ name, text: hit.text, ...(hit.target !== undefined ? { target: hit.target } : {}), part: hit.part, kind: hit.kind })),
        ...pictures.map((p) => ({ name: p.slot, slot: p.slot, kind: 'picture', ...(p.target !== undefined ? { target: p.target } : {}), part: p.part, mark: p.mark, sample: p.sample })),
      ],
    } : {}),
  };
}

const refusal = (message: string, remedy: string): Error => toError('E_VALIDATION', message, remedy);

/** The picture places that a name stands for; `name@target` is the one of them at that paragraph or table cell. */
export function picturesCalled(pictures: PicturePlace[], name: string): PicturePlace[] {
  const at = /^(.+)@([0-9A-Za-z_:]+)$/.exec(name);
  const wanted = (at ? at[1] : name).toLowerCase();
  return pictures.filter((p) => p.slot.toLowerCase() === wanted && (!at || p.target === at[2]));
}

/** A replacement of words, or a new picture for one place. */
export type FillAction = FillStep | { mark: string; picture: PictureSource };

/**
 * The replacements that give the named placeholders their values. Every name is checked first, and a name that cannot be filled exactly refuses
 * the whole call: an unknown name, a value of the wrong kind, a name in several places without `all`, two names for one place, or a place that an
 * edit cannot reach. A picture value fills every place of its name, `all` or not: one logo, one name.
 */
export function planFill(hits: PlaceholderHit[], values: ReadonlyArray<readonly [string, string | PictureSource]>, all: boolean, wording: FillWording, pictures: PicturePlace[] = []): FillAction[] {
  const taken = new Map<PlaceholderHit | PicturePlace, string>();
  const steps = new Map<string, FillAction>();
  const take = (place: PlaceholderHit | PicturePlace, name: string, label: string): void => {
    const other = taken.get(place);
    if (other !== undefined) throw refusal(`"${other}" and "${name}" name the same placeholder ${label}`, 'set it once.');
    taken.set(place, name);
  };
  for (const [name, value] of values) {
    const found = placeholdersCalled(hits, name);
    const places = picturesCalled(pictures, name);
    if (found.length === 0 && places.length === 0) {
      const there = [...new Set([...summarizePlaceholders(hits).names.map((n) => n.name), ...pictures.map((p) => p.slot)])];
      const listed = there.slice(0, 20).join(', ') + (there.length > 20 ? `, and ${there.length - 20} more` : '');
      throw refusal(`no placeholder is called "${name}"`, there.length === 0 ? 'the document has no placeholders left.' : `use one of these names: ${listed}.`);
    }
    if (typeof value !== 'string') {
      if (places.length === 0) throw refusal(`"${name}" takes a text, not a picture`, `give it words, such as {"${name}":"Acme"}.`);
      for (const place of places) {
        take(place, name, 'picture place');
        steps.set(place.mark, { mark: place.mark, picture: value });
      }
      continue;
    }
    if (found.length === 0) throw refusal(`"${name}" is a picture place, which takes a picture`, `pass ${wording.picture ?? `{"${name}":{"filePath":"logo.png"}} or {"fileData":"<base64>"}`}.`);
    const reachable = found.filter((h) => h.target !== undefined);
    if (reachable.length === 0) throw refusal(`"${name}" is in a paragraph that has no id, which fill cannot name`, 'fill it in a word processor.');
    if (reachable.length > 1 && !all) {
      throw refusal(
        `"${name}" stands for ${reachable.length} places: ${reachable.map((h) => `${clipLabel(h.text)} at ${h.target}`).join(', ')}`,
        `pass ${wording.all} to give every one of them the same value, or name one place as "${name}@${reachable[0].target}".`,
      );
    }
    for (const hit of reachable) {
      take(hit, name, hit.text);
      steps.set(`${hit.target}\n${hit.text}`, { target: hit.target!, find: hit.text, text: value });
    }
  }
  return [...steps.values()];
}
