import { createWordElement } from '../ooxml/ns';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { DocumentAST, NumberingSource } from '../ast';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { createHash } from 'crypto';

export const NUMBERING_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const NUMBERING_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
export const NUMBERING_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';

/** A list definition carries every level Word lets a list nest to (w:ilvl 0-8). */
export const LIST_LEVEL_COUNT = 9;

/** Word's own pattern: bullets cycle •, ◦, ▪; numbers cycle 1., a., i. and repeat. */
const BULLET_GLYPHS = ['•', '◦', '▪'];
const NUMBER_FORMATS = ['decimal', 'lowerLetter', 'lowerRoman'];
/** Each level sits one 0.5 inch step further in, with a 0.25 inch hanging marker. */
const LEVEL_INDENT_STEP = 720;
const LEVEL_HANGING = 360;
const OUTLINE_NUMBER_WIDTH = 540;
const OUTLINE_WIDTH_STEP = 120;

/** `outline` numbers 1, 1.1, 1.1.1 and is the numbering of headings and clauses. */
export type ListKind = 'bullet' | 'numbered' | 'outline';

interface ListLevelSpec {
  numFmt: string;
  lvlText: string;
  left: number;
  hanging: number;
}

/** What level `ilvl` (0-based, as in the file) of a new `kind` list holds. */
function listLevelSpec(kind: ListKind, ilvl: number): ListLevelSpec {
  if (kind === 'outline') {
    const lvlText = Array.from({ length: ilvl + 1 }, (_, i) => `%${i + 1}`).join('.');
    // Room for the number grows with its parts; the text of a level starts where its number is cleared.
    const hanging = OUTLINE_NUMBER_WIDTH + OUTLINE_WIDTH_STEP * ilvl;
    return { numFmt: 'decimal', lvlText, left: hanging, hanging };
  }
  const left = LEVEL_INDENT_STEP * (ilvl + 1);
  return kind === 'bullet'
    ? { numFmt: 'bullet', lvlText: BULLET_GLYPHS[ilvl % BULLET_GLYPHS.length], left, hanging: LEVEL_HANGING }
    : { numFmt: NUMBER_FORMATS[ilvl % NUMBER_FORMATS.length], lvlText: `%${ilvl + 1}.`, left, hanging: LEVEL_HANGING };
}

/** The `w:ind` of a level, and where it starts the text. */
function indentOf(level: Element | undefined): { ind: Element; left: number } | undefined {
  const ind = level?.getElementsByTagName('w:ind')[0];
  const left = Number(ind?.getAttribute('w:left') || ind?.getAttribute('w:start') || NaN);
  return ind && Number.isFinite(left) ? { ind, left } : undefined;
}

/** A new level one step further in than the level above it, by the step of the two levels above it, so it does not jump. */
function continueIndent(level: Element, above: Element | undefined, further: Element | undefined): void {
  const last = indentOf(above);
  const before = indentOf(further);
  const own = indentOf(level);
  if (!last || !before || !own || last.left <= before.left) return;
  own.ind.setAttribute('w:left', String(2 * last.left - before.left));
  const hanging = last.ind.getAttribute('w:hanging');
  if (hanging) own.ind.setAttribute('w:hanging', hanging);
}

/** `<w:lvl>` markup for the fallback writer; the DOM builder below writes the same level. */
function listLevelXml(kind: ListKind, ilvl: number): string {
  const spec = listLevelSpec(kind, ilvl);
  const glyph = [...spec.lvlText].map((c) => (c.charCodeAt(0) > 126 ? `&#${c.charCodeAt(0)};` : c)).join('');
  return (
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${spec.numFmt}"/>` +
    `<w:lvlText w:val="${glyph}"/><w:lvlJc w:val="left"/>` +
    `<w:pPr><w:ind w:left="${spec.left}" w:hanging="${spec.hanging}"/></w:pPr>` +
    (kind === 'bullet' ? `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr>` : ``) +
    `</w:lvl>`
  );
}

/**
 * A definition's identity (`w:nsid`): eight hex digits that follow the content,
 * so the same request gives the same bytes, and that no other definition in
 * the document already uses.
 */
function listNsid(kind: ListKind, absId: string, taken: Set<string>): string {
  for (let attempt = 0; ; attempt++) {
    const nsid = createHash('sha1').update(`astra-list:${kind}:${absId}:${attempt}`).digest('hex').slice(0, 8).toUpperCase();
    if (!taken.has(nsid)) return nsid;
  }
}

/** Child elements of `el` with this tag; unlike getElementsByTagName it never reaches into nested elements. */
function directChildren(el: Element, tag: string): Element[] {
  const out: Element[] = [];
  for (let node = el.firstChild; node; node = node.nextSibling) {
    if (node.nodeType === 1 && (node as Element).tagName === tag) out.push(node as Element);
  }
  return out;
}

export class NumberingManipulator {
  private ast: DocumentAST;

  constructor(ast: DocumentAST) {
    this.ast = ast;
  }

  /**
   * BX-03: parses word/numbering.xml into abstract + concrete maps keyed by
   * w:abstractNumId / w:numId. Tolerates missing/empty input (leaves maps as-is).
   * Elements keep their ownerDocument so later stubs can seed new nodes from it.
   */
  public parseNumbering(xmlStr: string): void {
    if (!xmlStr || typeof xmlStr !== 'string' || !xmlStr.includes('<')) return;
    assertNoXxe(xmlStr, 'word/numbering.xml');
    let doc: Document;
    try {
      doc = new DOMParser({
        errorHandler: {
          warning: () => {},
          error: (e: string) => { throw new Error(e); },
          fatalError: (f: string) => { throw new Error(f); },
        },
      }).parseFromString(xmlStr, 'text/xml');
    } catch {
      return;
    }
    if (!doc || !doc.documentElement) return;
    if (!this.ast.numbering) this.ast.numbering = { abstractNum: {}, concreteNum: {} };
    if (!this.ast.numbering.abstractNum) this.ast.numbering.abstractNum = {};
    if (!this.ast.numbering.concreteNum) this.ast.numbering.concreteNum = {};

    const abstracts = doc.getElementsByTagName('w:abstractNum');
    for (let i = 0; i < abstracts.length; i++) {
      const el = abstracts[i] as unknown as Element;
      const id = el.getAttribute('w:abstractNumId');
      if (id != null && id !== '') {
        (this.ast.numbering.abstractNum as Record<string, Element>)[id] = el as unknown as Element;
      }
    }
    const nums = doc.getElementsByTagName('w:num');
    for (let i = 0; i < nums.length; i++) {
      const el = nums[i] as unknown as Element;
      const id = el.getAttribute('w:numId');
      if (id != null && id !== '') {
        (this.ast.numbering.concreteNum as Record<string, Element>)[id] = el as unknown as Element;
      }
    }
    this.ast.numbering.source = this.readSource(doc.documentElement, xmlStr);
  }

  /**
   * Remembers the root element and the children that are not definitions, and
   * fingerprints the part and the definitions as read. Without a fingerprint
   * (the definitions cannot be serialized) the part is always rewritten.
   */
  private readSource(root: Element, partText: string): NumberingSource {
    const rootAttributes: NumberingSource['rootAttributes'] = [];
    for (let i = 0; i < root.attributes.length; i++) {
      const attribute = root.attributes.item(i);
      if (attribute) rootAttributes.push({ name: attribute.name, value: attribute.value });
    }
    const serializer = new XMLSerializer();
    const leading: string[] = [];
    const trailing: string[] = [];
    let seenDefinition = false;
    for (let node = root.firstChild; node; node = node.nextSibling) {
      if (node.nodeType !== 1) continue;
      const tag = (node as Element).tagName;
      if (tag === 'w:abstractNum' || tag === 'w:num') {
        seenDefinition = true;
        continue;
      }
      (seenDefinition ? trailing : leading).push(serializer.serializeToString(node));
    }
    let definitionsHash = '';
    try {
      definitionsHash = hashText(this.serializeDefinitions() ?? '');
    } catch { /* unreadable definitions: no fingerprint, the part is rewritten on save */ }
    return { rootAttributes, leading, trailing, partHash: hashText(partText), definitionsHash };
  }

  /**
   * True when the part currently in the package is the one that was read and
   * the definitions in the AST serialize to what they did then. The part can
   * then stay as it is, byte for byte.
   */
  public isUnchangedSincePartWasRead(currentPartText: string | null): boolean {
    const source = this.ast.numbering?.source;
    if (!source || source.definitionsHash === '' || currentPartText == null) return false;
    if (hashText(currentPartText) !== source.partHash) return false;
    try {
      return hashText(this.serializeDefinitions() ?? '') === source.definitionsHash;
    } catch {
      return false;
    }
  }

  // Ensures we reuse existing list definitions when possible to avoid XML bloat
  public getOrCreateList(type: ListKind): string {
    // Returns a concrete numId
    // BX-10 (manipulator scope): unknown styles must fail loudly instead of
    // silently coercing to the numbered branch below.
    if (type !== 'bullet' && type !== 'numbered' && type !== 'outline') {
      throw new Error(
        `Unknown list type '${String(type)}'. Expected 'bullet', 'numbered' or 'outline'. ` +
        `Re-read the document with inspect_document and retry with a valid list type.`
      );
    }
    // If none exists, creates abstractNum and num, returning new numId
    const concrete = (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>;
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;

    // 1. Reuse an existing definition whose top level is the requested style.
    // Only level 1 decides: a Word list that is numbered at level 1 and bulleted
    // at level 2 is a numbered list, and must not be handed out for a bullet list.
    for (const [numId, numEl] of Object.entries(concrete)) {
      try {
        const absRef = (numEl as Element).getElementsByTagName?.('w:abstractNumId')?.[0] as Element | undefined;
        const absId = absRef?.getAttribute?.('w:val');
        if (absId == null) continue;
        const absEl = abstract[absId];
        if (!absEl) continue;
        if (this.topLevelKind(absEl) === type) return numId;
      } catch {
        continue;
      }
    }

    // 2. No reusable definition — allocate fresh ids (bullet and numbered must
    // not share a numId; the old stub returned '1' for both styles).
    const usedNumIds = new Set(
      Object.keys(concrete).map((k) => parseInt(k, 10)).filter((n) => !Number.isNaN(n))
    );
    const usedAbsIds = new Set(
      Object.keys(abstract).map((k) => parseInt(k, 10)).filter((n) => !Number.isNaN(n))
    );
    // Conventional defaults: bullet -> numId 1 / abstractNumId 0,
    // numbered -> numId 2 / abstractNumId 1. Bump past max when taken.
    const preferredNum = type === 'bullet' ? 1 : 2;
    let numId = preferredNum;
    if (usedNumIds.has(numId)) {
      numId = Math.max(0, ...[...usedNumIds, 0]) + 1;
    }
    let absId = preferredNum - 1;
    if (usedAbsIds.has(absId)) {
      absId = Math.max(0, ...[...usedAbsIds, 0]) + 1;
    }

    // 3. Record a schema-complete definition with every level, so a list item
    // placed at any level (1-9) finds its marker and indent, and future calls
    // reuse it without XML bloat. The bullet glyphs are plain Unicode in Arial:
    // Word's own Symbol/Wingdings code points are private-use and show tofu
    // where those fonts are missing.
    try {
      const seedDoc = this.findSeedDocument();
      if (seedDoc) {
        const absEl = createWordElement(seedDoc, 'w:abstractNum');
        absEl.setAttribute('w:abstractNumId', String(absId));
        const nsid = createWordElement(seedDoc, 'w:nsid');
        nsid.setAttribute('w:val', listNsid(type, String(absId), this.takenNsids()));
        absEl.appendChild(nsid);
        const multiLevelType = createWordElement(seedDoc, 'w:multiLevelType');
        multiLevelType.setAttribute('w:val', type === 'outline' ? 'multilevel' : 'hybridMultilevel');
        absEl.appendChild(multiLevelType);
        for (let ilvl = 0; ilvl < LIST_LEVEL_COUNT; ilvl++) {
          absEl.appendChild(this.createLevel(seedDoc, type, ilvl));
        }
        const numEl = createWordElement(seedDoc, 'w:num');
        numEl.setAttribute('w:numId', String(numId));
        const absRefEl = createWordElement(seedDoc, 'w:abstractNumId');
        absRefEl.setAttribute('w:val', String(absId));
        numEl.appendChild(absRefEl);
        if (!this.ast.numbering.abstractNum) this.ast.numbering.abstractNum = {};
        if (!this.ast.numbering.concreteNum) this.ast.numbering.concreteNum = {};
        (this.ast.numbering.abstractNum as Record<string, Element>)[String(absId)] =
          absEl as unknown as Element;
        (this.ast.numbering.concreteNum as Record<string, Element>)[String(numId)] =
          numEl as unknown as Element;
      }
    } catch {
      // Non-fatal: still return the allocated id even if bookkeeping fails.
    }
    return String(numId);
  }

  /**
   * Where the text of a list item at `level` (from 1) starts, and how far its marker hangs before it, in twips, as the document's first list of
   * that kind defines them. Nothing is added to the document. Without such a list, the indents of the lists that this class creates.
   */
  public levelIndent(type: 'bullet' | 'numbered', level: number): { left: number; hanging: number } {
    const concrete = (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>;
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;
    for (const num of Object.values(concrete)) {
      const absId = directChildren(num, 'w:abstractNumId')[0]?.getAttribute('w:val');
      const definition = absId == null ? undefined : abstract[absId];
      if (!definition || this.topLevelKind(definition) !== type) continue;
      const lvl = directChildren(definition, 'w:lvl').find((l) => l.getAttribute('w:ilvl') === String(level - 1));
      const ind = lvl?.getElementsByTagName('w:ind')[0];
      const left = Number(ind?.getAttribute('w:left') || ind?.getAttribute('w:start') || NaN);
      if (Number.isFinite(left)) return { left, hanging: Number(ind?.getAttribute('w:hanging') ?? 0) || 0 };
    }
    return { left: 720 * level, hanging: 360 };
  }

  /**
   * A numbered list whose numbers are its own: a new `w:num` on the numbered definition that starts `level` at `start` and every other level
   * at 1. Returns its numId.
   */
  public newNumberedList(starts: ReadonlyMap<number, number>, kind: 'numbered' | 'outline' = 'numbered'): string {
    const base = this.getOrCreateList(kind);
    const concrete = (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>;
    const source = concrete[base];
    const reference = source ? directChildren(source, 'w:abstractNumId')[0] : undefined;
    if (!source || !reference) return base;
    const doc = source.ownerDocument as Document;
    const numId = String(Math.max(0, ...Object.keys(concrete).map((k) => parseInt(k, 10)).filter((n) => !Number.isNaN(n))) + 1);
    const num = createWordElement(doc, 'w:num');
    num.setAttribute('w:numId', numId);
    num.appendChild(this.startingAt(reference, starts));
    for (let ilvl = 0; ilvl < LIST_LEVEL_COUNT; ilvl++) {
      const override = createWordElement(doc, 'w:lvlOverride');
      override.setAttribute('w:ilvl', String(ilvl));
      const from = createWordElement(doc, 'w:startOverride');
      from.setAttribute('w:val', String(starts.get(ilvl) ?? 1));
      override.appendChild(from);
      num.appendChild(override);
    }
    concrete[numId] = num;
    return numId;
  }

  /** The levels that the list `numId` shows: those of its definition and those that the list itself overrides. */
  public levelsOf(numId: string): Element[] {
    const num = (this.ast.numbering?.concreteNum as Record<string, Element> | undefined)?.[numId];
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;
    if (!num) return [];
    const absId = directChildren(num, 'w:abstractNumId')[0]?.getAttribute('w:val') ?? '';
    let definition: Element | undefined = abstract[absId];
    // A list bound to a list style keeps its levels in the definition that carries the style.
    const linked = definition ? directChildren(definition, 'w:numStyleLink')[0]?.getAttribute('w:val') : undefined;
    if (linked) definition = Object.values(abstract).find((other) => directChildren(other, 'w:styleLink')[0]?.getAttribute('w:val') === linked);
    const own = definition ? directChildren(definition, 'w:lvl') : [];
    const overrides = directChildren(num, 'w:lvlOverride').flatMap((override) => directChildren(override, 'w:lvl'));
    return [...own, ...overrides];
  }

  /**
   * A list like `numId` on a definition of its own, so that what changes in its levels changes no other list. Returns its numId; the
   * numbering of the new list starts anew.
   */
  public copyList(numId: string): string {
    const concrete = (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>;
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;
    const source = concrete[numId];
    const definition = source ? abstract[directChildren(source, 'w:abstractNumId')[0]?.getAttribute('w:val') ?? ''] : undefined;
    if (!source || !definition) return numId;
    const nextId = (map: Record<string, Element>): string => String(Math.max(0, ...Object.keys(map).map((k) => parseInt(k, 10)).filter((n) => !Number.isNaN(n))) + 1);
    const absId = nextId(abstract);
    const copy = definition.cloneNode(true) as Element;
    copy.setAttribute('w:abstractNumId', absId);
    // The ids and links of the original would tie the copy to it again.
    for (const tag of ['w:nsid', 'w:tmpl', 'w:styleLink']) for (const el of directChildren(copy, tag)) copy.removeChild(el);
    for (const lvl of directChildren(copy, 'w:lvl')) for (const el of directChildren(lvl, 'w:pStyle')) lvl.removeChild(el);
    abstract[absId] = copy;
    const listId = nextId(concrete);
    const num = source.cloneNode(true) as Element;
    num.setAttribute('w:numId', listId);
    directChildren(num, 'w:abstractNumId')[0].setAttribute('w:val', absId);
    concrete[listId] = num;
    return listId;
  }

  /**
   * The reference of a new list to its definition. A start override counts only from the first item of its level, and Word shows a level
   * that has no item of its own, the 6 of "6.3", as the definition starts it: a list with such levels takes a copy of the definition that
   * starts them there.
   */
  private startingAt(reference: Element, starts: ReadonlyMap<number, number>): Node {
    const deepest = Math.max(...starts.keys());
    const upper = [...starts].filter(([ilvl, start]) => ilvl < deepest && start !== 1);
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;
    const definition = abstract[reference.getAttribute('w:val') ?? ''];
    if (upper.length === 0 || !definition) return reference.cloneNode(true);
    const id = String(Math.max(0, ...Object.keys(abstract).map((k) => parseInt(k, 10)).filter((n) => !Number.isNaN(n))) + 1);
    const copy = definition.cloneNode(true) as Element;
    copy.setAttribute('w:abstractNumId', id);
    // Word takes two definitions with one `w:nsid` for the same list.
    for (const nsid of directChildren(copy, 'w:nsid')) copy.removeChild(nsid);
    for (const [ilvl, start] of upper) {
      const level = directChildren(copy, 'w:lvl').find((l) => l.getAttribute('w:ilvl') === String(ilvl));
      if (level) directChildren(level, 'w:start')[0]?.setAttribute('w:val', String(start));
    }
    abstract[id] = copy;
    const changed = reference.cloneNode(true) as Element;
    changed.setAttribute('w:val', id);
    return changed;
  }

  /**
   * What level 1 of a definition is, or null when the definition is not a plain
   * list: it has no level 1, its level 1 shows no marker, or it belongs to a
   * paragraph style (heading numbering) or to another list's style, so handing
   * it to list items would tangle them with that style's numbers.
   */
  private topLevelKind(absEl: Element): ListKind | null {
    if (this.isStyleBound(absEl)) return null;
    const top = directChildren(absEl, 'w:lvl').find((lvl) => lvl.getAttribute('w:ilvl') === '0');
    if (!top) return null;
    const fmt = directChildren(top, 'w:numFmt')[0]?.getAttribute('w:val');
    if (fmt === 'bullet') return 'bullet';
    if (!fmt || fmt === 'none') return null;
    // A second level that repeats the number of the first (1.1) makes it an outline, which a plain numbered list does not take over.
    const second = directChildren(absEl, 'w:lvl').find((lvl) => lvl.getAttribute('w:ilvl') === '1');
    const text = second ? directChildren(second, 'w:lvlText')[0]?.getAttribute('w:val') ?? '' : '';
    return text.startsWith('%1.%2') ? 'outline' : 'numbered';
  }

  /** True for numbering that belongs to a paragraph style (headings) or to another list's style. */
  private isStyleBound(absEl: Element): boolean {
    return (
      directChildren(absEl, 'w:numStyleLink').length > 0 ||
      directChildren(absEl, 'w:styleLink').length > 0 ||
      directChildren(absEl, 'w:lvl').some((lvl) => directChildren(lvl, 'w:pStyle').length > 0)
    );
  }

  /** The `w:lvl` for level `ilvl` (0-based) of a new `kind` list, built in `doc`. */
  private createLevel(doc: Document, kind: ListKind, ilvl: number): Element {
    const spec = listLevelSpec(kind, ilvl);
    const lvl = createWordElement(doc, 'w:lvl');
    lvl.setAttribute('w:ilvl', String(ilvl));
    const withVal = (tag: string, val: string): Element => {
      const el = createWordElement(doc, tag);
      el.setAttribute('w:val', val);
      return el;
    };
    lvl.appendChild(withVal('w:start', '1'));
    lvl.appendChild(withVal('w:numFmt', spec.numFmt));
    lvl.appendChild(withVal('w:lvlText', spec.lvlText));
    lvl.appendChild(withVal('w:lvlJc', 'left'));
    const pPr = createWordElement(doc, 'w:pPr');
    const ind = createWordElement(doc, 'w:ind');
    ind.setAttribute('w:left', String(spec.left));
    ind.setAttribute('w:hanging', String(spec.hanging));
    pPr.appendChild(ind);
    lvl.appendChild(pPr);
    if (kind === 'bullet') {
      const rPr = createWordElement(doc, 'w:rPr');
      const fonts = createWordElement(doc, 'w:rFonts');
      fonts.setAttribute('w:ascii', 'Arial');
      fonts.setAttribute('w:hAnsi', 'Arial');
      fonts.setAttribute('w:cs', 'Arial');
      rPr.appendChild(fonts);
      lvl.appendChild(rPr);
    }
    return lvl;
  }

  /** Every `w:nsid` in use, upper-cased, so a new definition never repeats one. */
  private takenNsids(): Set<string> {
    const taken = new Set<string>();
    for (const absEl of Object.values((this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>)) {
      const val = directChildren(absEl, 'w:nsid')[0]?.getAttribute('w:val');
      if (val) taken.add(val.toUpperCase());
    }
    return taken;
  }

  /**
   * Gives the definition behind `numId` every level 1-9 it lacks, in place, so
   * a list item placed at any level finds its marker and indent. Lists written
   * by earlier versions have one level, and short lists from Word can end at 3;
   * they upgrade the first time an item uses them. Levels already there, and
   * levels a `w:num` supplies through `w:lvlOverride`, are never touched. An
   * unknown `numId` is left alone, and so is numbering that belongs to a
   * paragraph style (heading numbering): its levels are the style's to define.
   */
  public ensureLevels(numId: string): void {
    const numEl = (this.ast.numbering?.concreteNum as Record<string, Element> | undefined)?.[numId];
    const absId = numEl?.getElementsByTagName?.('w:abstractNumId')?.[0]?.getAttribute?.('w:val');
    const absEl = absId != null ? (this.ast.numbering?.abstractNum as Record<string, Element> | undefined)?.[absId] : undefined;
    if (!numEl || !absEl || this.isStyleBound(absEl)) return;

    const present = new Map<number, Element>();
    for (const lvl of directChildren(absEl, 'w:lvl')) {
      const ilvl = parseInt(lvl.getAttribute('w:ilvl') ?? '', 10);
      if (Number.isInteger(ilvl)) present.set(ilvl, lvl);
    }
    const overridden = new Set<number>();
    for (const override of directChildren(numEl, 'w:lvlOverride')) {
      if (directChildren(override, 'w:lvl').length === 0) continue;
      const ilvl = parseInt(override.getAttribute('w:ilvl') ?? '', 10);
      if (Number.isInteger(ilvl)) overridden.add(ilvl);
    }
    const missing: number[] = [];
    for (let ilvl = 0; ilvl < LIST_LEVEL_COUNT; ilvl++) {
      if (!present.has(ilvl) && !overridden.has(ilvl)) missing.push(ilvl);
    }
    if (missing.length === 0) return;

    const doc = absEl.ownerDocument as unknown as Document | null;
    if (!doc) return;
    const lowest = [...present.entries()].sort(([a], [b]) => a - b)[0];
    const lowestFmt = lowest ? directChildren(lowest[1], 'w:numFmt')[0]?.getAttribute('w:val') : undefined;
    const kind: ListKind = this.topLevelKind(absEl) ?? (lowestFmt && lowestFmt !== 'bullet' ? 'numbered' : 'bullet');
    for (const ilvl of missing) {
      const lvl = this.createLevel(doc, kind, ilvl);
      if (kind !== 'outline') continueIndent(lvl, present.get(ilvl - 1), present.get(ilvl - 2));
      // Keep w:lvl in level order: before the first existing level above this one.
      const next = [...present.entries()].filter(([k]) => k > ilvl).sort(([a], [b]) => a - b)[0];
      if (next) absEl.insertBefore(lvl, next[1]);
      else absEl.appendChild(lvl);
      present.set(ilvl, lvl);
    }

    // A definition that nests is multilevel: a missing or single-level type would contradict its levels.
    const typeEl = directChildren(absEl, 'w:multiLevelType')[0];
    if (typeEl) {
      if (typeEl.getAttribute('w:val') === 'singleLevel') typeEl.setAttribute('w:val', 'hybridMultilevel');
    } else {
      const created = createWordElement(doc, 'w:multiLevelType');
      created.setAttribute('w:val', 'hybridMultilevel');
      const nsid = directChildren(absEl, 'w:nsid')[0];
      absEl.insertBefore(created, nsid ? nsid.nextSibling : absEl.firstChild);
    }
  }

  private findSeedDocument(): Document | null {
    for (const existing of Object.values(
      (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>
    )) {
      const doc = (existing as Element)?.ownerDocument;
      if (doc) return doc as unknown as Document;
    }
    for (const existing of Object.values(
      (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>
    )) {
      const doc = (existing as Element)?.ownerDocument;
      if (doc) return doc as unknown as Document;
    }
    for (const section of this.ast.sections ?? []) {
      for (const node of section.nodes ?? []) {
        const doc = (node.xml as Element)?.ownerDocument;
        if (doc) return doc as unknown as Document;
      }
    }
    return null;
  }

  // Handles complex task of continuing an interrupted list
  public continueList(previousNodeId: string): string {
    // BX-03: real continuation — looks up the numId of the previous list item
    // and returns it so the new item joins the same numbering sequence.
    // Throws loudly when the anchor is unknown or carries no list numbering
    // (the old stub unconditionally returned '1', forking every continued
    // list into the wrong sequence after save/reload).
    if (!previousNodeId || typeof previousNodeId !== 'string') {
      throw new Error(
        `continueList requires a previous list node id; received '${String(previousNodeId)}'. ` +
        `Re-read the document with inspect_document and retry with a valid node id.`
      );
    }
    let prev: { xml: Element } | undefined;
    for (const section of this.ast.sections ?? []) {
      const found = (section.nodes ?? []).find(n => n.id === previousNodeId);
      if (found) { prev = found; break; }
    }
    if (!prev) {
      throw new Error(
        `Node ${previousNodeId} not found for list continuation. ` +
        `Re-read the document with inspect_document and retry with valid node ids.`
      );
    }
    try {
      const numPr = prev.xml.getElementsByTagName('w:numPr')[0] as Element | undefined;
      const numIdEl = numPr?.getElementsByTagName('w:numId')[0] as Element | undefined;
      const numId = numIdEl?.getAttribute('w:val');
      if (numId != null && numId !== '') return numId;
    } catch { /* fall through to loud error */ }
    throw new Error(
      `Node ${previousNodeId} carries no list numbering (missing w:numPr/w:numId), so there is no list to continue. ` +
      `Create a list on it first ('create'), then continue from the list item id.`
    );
  }

  /**
   * BX-03: serializes ast.numbering back to a standalone word/numbering.xml
   * payload. Returns null when the AST holds no numbering definitions (so
   * rezip never creates a spurious part for documents without lists).
   * Stored stub elements are re-serialized verbatim; when none carry an
   * ownerDocument-serializable form, minimal schema-shaped definitions are
   * emitted instead so the file always parses.
   */
  public serializeNumbering(): string | null {
    const definitions = this.serializeDefinitions();
    if (definitions === null) return null;
    const source = this.ast.numbering?.source;
    const attributes = [...(source?.rootAttributes ?? [])];
    if (!attributes.some(attribute => attribute.name === 'xmlns:w')) {
      attributes.unshift({ name: 'xmlns:w', value: NUMBERING_NS });
    }
    const rootAttributes = attributes
      .map(attribute => ` ${attribute.name}="${escapeAttributeValue(attribute.value)}"`)
      .join('');
    return (
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:numbering${rootAttributes}>` +
      (source?.leading ?? []).join('') +
      definitions +
      (source?.trailing ?? []).join('') +
      `</w:numbering>`
    );
  }

  /** The w:abstractNum elements followed by the w:num elements, or null when there are none. */
  private serializeDefinitions(): string | null {
    const abstract = (this.ast.numbering?.abstractNum ?? {}) as Record<string, Element>;
    const concrete = (this.ast.numbering?.concreteNum ?? {}) as Record<string, Element>;
    const absIds = Object.keys(abstract);
    const numIds = Object.keys(concrete);
    if (absIds.length === 0 && numIds.length === 0) return null;

    const serializer = new XMLSerializer();
    const parts: string[] = [];
    const serializeEl = (el: Element): string | null => {
      try {
        const s = serializer.serializeToString(el);
        if (s && s.includes('<')) return s;
      } catch { /* fall through to minimal shape */ }
      return null;
    };

    // Abstract definitions first (schema order: abstractNum* then num*).
    const orderedAbs = [...absIds].sort((a, b) => Number(a) - Number(b));
    for (const id of orderedAbs) {
      const s = serializeEl(abstract[id]);
      if (s) {
        parts.push(s);
      } else {
        // Fail-closed: when the stored abstract cannot be serialized and its
        // numFmt cannot be read (missing, empty, or throwing), do not guess
        // bullet — guessing would silently demote a numbered list to bullets.
        // Readable numFmt values keep the preserve-type behavior below.
        let fmt: 'bullet' | 'decimal';
        try {
          const fmts = (abstract[id] as Element).getElementsByTagName?.('w:numFmt') ?? [];
          const v = (fmts[0] as Element | undefined)?.getAttribute?.('w:val');
          if (v === 'bullet') fmt = 'bullet';
          else if (v && v !== 'bullet') fmt = 'decimal';
          else {
            throw new Error(
              `Cannot serialize numbering abstract ${id}: w:numFmt is missing or empty, ` +
              `so the list type cannot be determined without risking bullet/number demotion. ` +
              `Re-read the document with inspect_document and retry the save.`
            );
          }
        } catch (err) {
          if (err instanceof Error && err.message.includes(`numbering abstract ${id}`)) throw err;
          throw new Error(
            `Cannot serialize numbering abstract ${id}: w:numFmt is unreadable, ` +
            `so the list type cannot be determined without risking bullet/number demotion. ` +
            `Re-read the document with inspect_document and retry the save.`
          );
        }
        const kind: ListKind = fmt === 'bullet' ? 'bullet' : 'numbered';
        const levels = Array.from({ length: LIST_LEVEL_COUNT }, (_, ilvl) => listLevelXml(kind, ilvl)).join('');
        parts.push(
          `<w:abstractNum w:abstractNumId="${id}">` +
          `<w:nsid w:val="${listNsid(kind, id, new Set())}"/><w:multiLevelType w:val="hybridMultilevel"/>` +
          levels +
          `</w:abstractNum>`
        );
      }
    }
    const orderedNum = [...numIds].sort((a, b) => Number(a) - Number(b));
    for (const id of orderedNum) {
      const s = serializeEl(concrete[id]);
      if (s) {
        parts.push(s);
      } else {
        const absRef = orderedAbs.length > 0 ? orderedAbs[0] : '0';
        parts.push(
          `<w:num w:numId="${id}"><w:abstractNumId w:val="${absRef}"/></w:num>`
        );
      }
    }

    return parts.join('');
  }
}

function hashText(text: string): string {
  return createHash('sha1').update(text, 'utf8').digest('hex');
}

function escapeAttributeValue(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/"/g, '&quot;')
    .replace(/\t/g, '&#9;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;');
}
