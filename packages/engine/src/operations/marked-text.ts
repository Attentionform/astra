/** The text of an operation that carries `markdown: true`: written with the marks that table cells read. */
import type { DocumentAST } from '../ast';
import type { DocxParser } from '../parser';
import { createWordElement } from '../ooxml/ns';
import { takeRevisionId } from '../ooxml/revision-ids';
import { trackInsertedRuns } from '../ooxml/tracked-marks';
import { toError } from '../errors';
import { createTextElement } from './base';
import { appendCellRuns, lookOfRun } from './cell-text';

/** Stands where the marked text goes while the ordinary writer makes the edit: no document holds these characters. */
export const MARKED_PLACE = '\uE000\uE001\uE002';

const elementsOf = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

/** A run like `run` that holds `text` and `others`; `undefined` when there is nothing to hold. */
function partOf(run: Element, text: string, others: Element[], textFirst: boolean): Element | undefined {
  if (!text && others.length === 0) return undefined;
  const part = createWordElement(run.ownerDocument as Document, 'w:r');
  const properties = elementsOf(run).find((el) => el.tagName === 'w:rPr');
  if (properties) part.appendChild(properties.cloneNode(true));
  const words = text ? [createTextElement(run.ownerDocument as Document, text)] : [];
  for (const child of textFirst ? [...words, ...others] : [...others, ...words]) part.appendChild(child);
  return part;
}

/** Puts the marked text where `place` holds marks. Returns the revision ids that the change made and dropped. */
function writeAt(place: Element, markdown: string, ast: DocumentAST, parser: DocxParser | undefined): { made: number[]; dropped: number[] } {
  const run = place.parentNode as Element;
  const holder = run.parentNode as Element;
  // One run can hold several matches with the words between them.
  const words = (place.textContent ?? '').split(MARKED_PLACE);
  const content = elementsOf(run).filter((el) => el.tagName !== 'w:rPr');
  const at = content.indexOf(place);
  const linked = holder.tagName === 'w:hyperlink';
  const parts: (Element | undefined)[] = [];
  let links = false;
  for (let i = 0; i < words.length; i++) {
    if (i > 0) {
      const scratch = createWordElement(run.ownerDocument as Document, 'w:p');
      const marked = appendCellRuns(run.ownerDocument as Document, scratch, markdown, lookOfRun(run, linked), { ast, parser });
      links ||= marked.some((el) => el.tagName === 'w:hyperlink');
      parts.push(...marked);
    }
    const first = i === 0;
    const last = i === words.length - 1;
    if (first) parts.push(partOf(run, words[i], content.slice(0, at), false));
    else parts.push(partOf(run, words[i], last ? content.slice(at + 1) : [], true));
  }
  if (linked && links) {
    throw toError('E_VALIDATION', 'a link cannot be written inside a link', 'leave the link out of text, or replace words outside the existing link.');
  }
  for (const part of parts) if (part) holder.insertBefore(part, run);
  holder.removeChild(run);
  if (!links || holder.tagName !== 'w:ins') return { made: [], dropped: [] };
  // A link cannot stand inside an insertion: the insertion is taken apart and its runs are marked again, those of the link inside it.
  const outer = holder.parentNode as Element;
  const moved = elementsOf(holder);
  for (const el of moved) outer.insertBefore(el, holder);
  outer.removeChild(holder);
  const made = trackInsertedRuns(moved, {
    author: holder.getAttribute('w:author') ?? '',
    date: holder.getAttribute('w:date') ?? '',
    next: () => takeRevisionId(ast),
  });
  return { made, dropped: [Number(holder.getAttribute('w:id'))] };
}

/** Writes `markdown` at every marked place of the body. Returns the revision ids of the edit, `revisionIds` brought up to date. */
export function writeMarkedPlaces(ast: DocumentAST, parser: DocxParser | undefined, markdown: string, revisionIds: number[]): number[] {
  let ids = revisionIds;
  for (const node of ast.sections.flatMap((section) => section.nodes)) {
    const xml = node.xml as Element | undefined;
    if (!xml?.getElementsByTagName) continue;
    const places = Array.from(xml.getElementsByTagName('w:t')).filter((t) => t.textContent?.includes(MARKED_PLACE));
    for (const place of places) {
      const { made, dropped } = writeAt(place, markdown, ast, parser);
      ids = [...ids.filter((id) => !dropped.includes(id)), ...made];
    }
  }
  return ids;
}
