/**
 * Compares two .docx files by what they contain, not by their bytes.
 *
 * `contentDifferences` is for ASTra against ASTra (reject against the original, accept against the untracked
 * result). `shapeDifferences` is for ASTra against Word, which rewrites the XML. `untouchedDifferences` is the
 * strict form for content an operation must not touch.
 */
import AdmZip from 'adm-zip';
import { createHash } from 'node:crypto';
import { DOMParser } from '@xmldom/xmldom';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

type XmlElement = any; // eslint-disable-line @typescript-eslint/no-explicit-any
interface Node { n: string; a?: Record<string, string>; c?: Array<Node | string> }
interface Relationship { type: string; target: string; external: boolean }

const PROPERTY_CONTAINERS = new Set(['rPr', 'pPr', 'tblPr', 'trPr', 'tcPr', 'sectPr', 'tblPrEx']);
const TEXT_ELEMENTS = new Set(['t', 'delText', 'instrText', 'delInstrText']);
const NOTE_REFERENCES: Record<string, [string, string]> = {
  footnoteReference: ['word/footnotes.xml', 'footnote'],
  endnoteReference: ['word/endnotes.xml', 'endnote'],
  commentReference: ['word/comments.xml', 'comment'],
  commentRangeStart: ['word/comments.xml', 'comment'],
  commentRangeEnd: ['word/comments.xml', 'comment'],
};
const TOGGLES = new Set(['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'keepNext', 'keepLines', 'pageBreakBefore', 'tblHeader', 'cantSplit']);

const children = (el: XmlElement): XmlElement[] => Array.from(el.childNodes as ArrayLike<XmlElement>).filter((c) => c.nodeType === 1);
const attributes = (el: XmlElement): XmlElement[] => Array.from(el.attributes as ArrayLike<XmlElement>);
const wattr = (el: XmlElement | undefined, name: string): string | undefined =>
  el && el.hasAttributeNS(W, name) ? el.getAttributeNS(W, name) : undefined;
const child = (el: XmlElement, local: string): XmlElement | undefined => children(el).find((c) => c.localName === local);

class Package {
  private readonly zip: AdmZip;
  private readonly parsed = new Map<string, XmlElement | null>();

  constructor(buffer: Buffer) {
    this.zip = new AdmZip(buffer);
  }

  names(): string[] {
    return this.zip.getEntries().filter((e) => !e.isDirectory).map((e) => e.entryName).sort();
  }

  bytes(name: string): Buffer | undefined {
    return this.zip.getEntry(name)?.getData();
  }

  xml(name: string): XmlElement | null {
    if (!this.parsed.has(name)) {
      const data = this.bytes(name);
      this.parsed.set(name, data ? new DOMParser().parseFromString(data.toString('utf8').replace(/^\uFEFF/, ''), 'text/xml').documentElement : null);
    }
    return this.parsed.get(name) ?? null;
  }

  relationships(part: string): Map<string, Relationship> {
    const slash = part.lastIndexOf('/');
    const dir = part.slice(0, slash + 1);
    const root = this.xml(`${dir}_rels/${part.slice(slash + 1)}.rels`);
    const found = new Map<string, Relationship>();
    for (const el of root ? children(root) : []) {
      const external = el.getAttribute('TargetMode') === 'External';
      const raw = el.getAttribute('Target') as string;
      let target = raw;
      if (!external) {
        const segments: string[] = [];
        for (const segment of (raw.startsWith('/') ? raw.slice(1) : dir + raw).split('/')) {
          if (segment === '..') segments.pop();
          else if (segment !== '.') segments.push(segment);
        }
        target = segments.join('/');
      }
      found.set(el.getAttribute('Id'), { type: String(el.getAttribute('Type')).split('/').pop() ?? '', target, external });
    }
    return found;
  }
}

/** Turns one element into a comparable tree. `semantic` ignores what does not change meaning. */
class Canonicaliser {
  constructor(private readonly pkg: Package, private readonly semantic: boolean) {}

  element(el: XmlElement, part: string, seen: ReadonlySet<string> = new Set()): Node | null {
    const local: string = el.localName;
    const word = el.namespaceURI === W;
    if (this.semantic && word && (local === 'proofErr' || local === 'lastRenderedPageBreak')) return null;
    if (this.semantic && word && (local === 'bookmarkStart' || local === 'bookmarkEnd') && wattr(el, 'name') === '_GoBack') return null;

    const a: Record<string, string> = {};
    for (const attr of attributes(el)) {
      const ns: string = attr.namespaceURI ?? '';
      const name: string = attr.localName;
      if (attr.name === 'xmlns' || attr.prefix === 'xmlns' || name === 'Ignorable') continue;
      if (ns === W14 && (name === 'paraId' || name === 'textId')) continue;
      if (this.semantic) {
        if (name.startsWith('rsid')) continue;
        if (name === 'space' && TEXT_ELEMENTS.has(local)) continue;
        if (ns === W && name === 'id' && !NOTE_REFERENCES[local]) continue;
        if (word && name === 'date' && ns === W) continue;
        if ((local === 'docPr' || local === 'cNvPr') && name === 'id') continue;
        if (name === 'anchorId' || name === 'editId') continue;
        // Portrait is the default orientation of a page (ECMA-376 17.6.13): stated or not, the page is the same.
        if (word && local === 'pgSz' && name === 'orient' && attr.value === 'portrait') continue;
      }
      if (ns === R) {
        a[`r:${name}`] = this.target(attr.value, part, seen);
        continue;
      }
      let value: string = attr.value;
      if (this.semantic && word && name === 'val' && TOGGLES.has(local)) {
        if (value === '1' || value === 'true' || value === 'on') continue;
        value = '0';
      }
      a[ns && ns !== el.namespaceURI ? `{${ns}}${name}` : name] = value;
    }

    const note = word ? NOTE_REFERENCES[local] : undefined;
    // Relationship ids are compared by what they point at (see above), never by their number.
    if (note && a.id !== undefined) a.id = this.note(note[0], note[1], a.id, seen);

    const c: Array<Node | string> = [];
    if (word && TEXT_ELEMENTS.has(local)) {
      let text: string = el.textContent ?? '';
      // Without xml:space="preserve" Word drops leading and trailing blanks, so they are not content.
      if (this.semantic && el.getAttribute('xml:space') !== 'preserve') text = text.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
      c.push(text);
    } else {
      for (const kid of Array.from(el.childNodes as ArrayLike<XmlElement>)) {
        if (kid.nodeType === 1) {
          const node = this.element(kid, part, seen);
          if (node) c.push(node);
        } else if ((kid.nodeType === 3 || kid.nodeType === 4) && String(kid.data).trim() !== '') {
          c.push(String(kid.data));
        }
      }
    }

    const name = word ? `w:${local}` : `{${el.namespaceURI ?? ''}}${local}`;
    const node: Node = { n: name };
    if (Object.keys(a).length) node.a = Object.fromEntries(Object.entries(a).sort(([x], [y]) => x.localeCompare(y)));
    let kids = c;
    if (this.semantic && word && PROPERTY_CONTAINERS.has(local)) {
      kids = [...c].sort((x, y) => JSON.stringify(x).localeCompare(JSON.stringify(y)));
      if (kids.length === 0 && !node.a) return null;
    }
    if (this.semantic) kids = mergeRuns(kids);
    if (kids.length) node.c = kids;
    return node;
  }

  private target(id: string, part: string, seen: ReadonlySet<string>): string {
    const rel = this.pkg.relationships(part).get(id);
    if (!rel) return `missing:${id}`;
    if (rel.external) return `external:${rel.target}`;
    if (seen.has(rel.target)) return `cycle:${rel.type}`;
    const data = this.pkg.bytes(rel.target);
    if (!data) return `missing:${rel.target}`;
    const root = rel.target.endsWith('.xml') ? this.pkg.xml(rel.target) : null;
    const content = root ? JSON.stringify(this.element(root, rel.target, new Set([...seen, rel.target]))) : data;
    return `${rel.type}:${createHash('sha1').update(content).digest('hex')}`;
  }

  private note(part: string, tag: string, id: string, seen: ReadonlySet<string>): string {
    const root = this.pkg.xml(part);
    const note = root ? children(root).find((n) => n.localName === tag && wattr(n, 'id') === id) : undefined;
    if (!note) return `missing:${tag} ${id}`;
    const body = children(note).map((n) => this.element(n, part, seen));
    return JSON.stringify(body);
  }
}

/** Adjacent runs with the same properties are one run; adjacent text inside it is one text. */
function mergeRuns(kids: Array<Node | string>): Array<Node | string> {
  const out: Array<Node | string> = [];
  const properties = (run: Node) => JSON.stringify([run.a ?? null, (run.c ?? []).find((k) => typeof k !== 'string' && k.n === 'w:rPr') ?? null]);
  for (const kid of kids) {
    const last = out[out.length - 1];
    if (typeof kid !== 'string' && kid.n === 'w:r' && last && typeof last !== 'string' && last.n === 'w:r' && properties(last) === properties(kid)) {
      const merged = [...(last.c ?? [])];
      for (const part of kid.c ?? []) {
        if (typeof part !== 'string' && part.n === 'w:rPr') continue;
        const prev = merged[merged.length - 1];
        if (typeof part !== 'string' && typeof prev === 'object' && prev.n === part.n && ['w:t', 'w:delText', 'w:instrText'].includes(part.n)) {
          merged[merged.length - 1] = { n: prev.n, c: [`${prev.c?.[0] ?? ''}${part.c?.[0] ?? ''}`] };
        } else {
          merged.push(part);
        }
      }
      out[out.length - 1] = { ...last, c: merged };
    } else {
      out.push(kid);
    }
  }
  return out;
}

function firstDifference(expected: Node | string | undefined, actual: Node | string | undefined, path: string): string | null {
  if (expected === undefined && actual === undefined) return null;
  if (expected === undefined) return `${path}: extra ${brief(actual!)}`;
  if (actual === undefined) return `${path}: missing ${brief(expected)}`;
  if (typeof expected === 'string' || typeof actual === 'string') {
    return expected === actual ? null : `${path}: ${brief(expected)} became ${brief(actual)}`;
  }
  if (expected.n !== actual.n) return `${path}: ${brief(expected)} became ${brief(actual)}`;
  const here = `${path}/${expected.n.replace(/^\{[^}]*\}/, '')}`;
  if (JSON.stringify(expected.a ?? {}) !== JSON.stringify(actual.a ?? {})) {
    return `${here}: attributes ${JSON.stringify(expected.a ?? {})} became ${JSON.stringify(actual.a ?? {})}`.slice(0, 400);
  }
  const length = Math.max(expected.c?.length ?? 0, actual.c?.length ?? 0);
  for (let i = 0; i < length; i++) {
    const found = firstDifference(expected.c?.[i], actual.c?.[i], `${here}[${i}]`);
    if (found) return found;
  }
  return null;
}

const brief = (node: Node | string): string => JSON.stringify(node).slice(0, 160);

const EMPTY_STORY = (node: Node): boolean => !/"w:(t|drawing|pict|object|fldChar|instrText|tbl|sym)"/.test(JSON.stringify(node));

export interface ContentOptions {
  /** After a rejection, definitions the edit had to add may stay, as Word leaves them. */
  allowAddedDefinitions?: boolean;
}

function definitions(pkg: Package, canon: Canonicaliser, part: string): Map<string, Node> {
  const root = pkg.xml(part);
  const found = new Map<string, Node>();
  for (const el of root ? children(root) : []) {
    const key = `${el.localName}:${wattr(el, 'styleId') ?? wattr(el, 'abstractNumId') ?? wattr(el, 'numId') ?? ''}`;
    if (el.localName === 'latentStyles') continue;
    const node = canon.element(el, part);
    if (node) found.set(key, node);
  }
  return found;
}

/** Every way the content of `actual` differs from `expected`. An empty list means the same content. */
export function contentDifferences(expected: Buffer, actual: Buffer, options: ContentOptions = {}): string[] {
  const [a, b] = [new Package(expected), new Package(actual)];
  const [ca, cb] = [new Canonicaliser(a, true), new Canonicaliser(b, true)];
  const out: string[] = [];

  const body = (pkg: Package, canon: Canonicaliser) => canon.element(child(pkg.xml('word/document.xml')!, 'body')!, 'word/document.xml')!;
  const left = body(a, ca);
  let right = body(b, cb);
  if (options.allowAddedDefinitions) {
    const references = new Set(JSON.stringify(left).match(/"w:(header|footer)Reference","a":\{[^}]*\}/g) ?? []);
    const prune = (node: Node): Node => ({
      ...node,
      ...(node.c && {
        c: node.c
          .filter((k) => {
            if (typeof k === 'string' || !/^w:(header|footer)Reference$/.test(k.n)) return true;
            const known = [...references].some((r) => r.includes(JSON.stringify(k.a)));
            return known || !isEmptyReference(b, cb, k);
          })
          .map((k) => (typeof k === 'string' ? k : prune(k))),
      }),
    });
    right = prune(right);
  }
  const bodyDifference = firstDifference(left, right, 'document');
  if (bodyDifference) out.push(bodyDifference);

  for (const part of ['word/styles.xml', 'word/numbering.xml']) {
    const [before, after] = [definitions(a, ca, part), definitions(b, cb, part)];
    for (const [key, node] of before) {
      let other = after.get(key);
      // A list edit may extend an existing abstract numbering with the levels it needs; Word leaves them too.
      if (options.allowAddedDefinitions && other && key.startsWith('abstractNum:') && node.c && other.c) {
        const known = new Set(node.c.filter((k): k is Node => typeof k !== 'string' && k.n === 'w:lvl').map((k) => k.a?.ilvl));
        other = { ...other, c: other.c.filter((k) => typeof k === 'string' || k.n !== 'w:lvl' || known.has(k.a?.ilvl)) };
      }
      const found = firstDifference(node, other, `${part} ${key}`);
      if (found) out.push(found);
    }
    if (!options.allowAddedDefinitions) {
      for (const key of after.keys()) if (!before.has(key)) out.push(`${part} ${key}: added`);
    }
  }

  const before = new Set(unusedEntries(expected));
  for (const entry of unusedEntries(actual)) if (!before.has(entry)) out.push(`unused entry left behind: ${entry}`);
  return out;
}

function isEmptyReference(pkg: Package, canon: Canonicaliser, reference: Node): boolean {
  const hash = reference.a?.['r:id'];
  for (const rel of pkg.relationships('word/document.xml').values()) {
    if (rel.external || (rel.type !== 'header' && rel.type !== 'footer')) continue;
    const root = pkg.xml(rel.target);
    if (!root) continue;
    const node = canon.element(root, rel.target, new Set([rel.target]))!;
    if (hash === `${rel.type}:${createHash('sha1').update(JSON.stringify(node)).digest('hex')}`) return EMPTY_STORY(node);
  }
  return false;
}

/** Notes nobody refers to, relationships nobody uses and media nobody points at. */
export function unusedEntries(buffer: Buffer): string[] {
  const pkg = new Package(buffer);
  const out: string[] = [];
  for (const [part, tag] of [['word/footnotes.xml', 'footnote'], ['word/endnotes.xml', 'endnote'], ['word/comments.xml', 'comment']] as const) {
    const root = pkg.xml(part);
    for (const note of root ? children(root) : []) {
      if (note.localName !== tag || wattr(note, 'type')) continue;
      const id = wattr(note, 'id');
      const reference = new RegExp(`:${tag}Reference\\b[^>]*:id="${id}"`);
      const stories = pkg.names().filter((n) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n));
      if (!stories.some((n) => reference.test(pkg.bytes(n)!.toString('utf8')))) out.push(`${tag} ${id}`);
    }
  }
  const targets = new Set<string>();
  for (const name of pkg.names()) {
    const match = name.match(/^(.*\/)?_rels\/(.+)\.rels$/);
    if (!match) continue;
    const source = `${match[1] ?? ''}${match[2]}`;
    const text = pkg.bytes(source)?.toString('utf8') ?? '';
    for (const [id, rel] of pkg.relationships(source)) {
      if (!rel.external) targets.add(rel.target);
      if (['image', 'hyperlink', 'chart', 'header', 'footer'].includes(rel.type) && !text.includes(`"${id}"`)) {
        out.push(`${source} relationship to ${rel.type} ${rel.target}`);
      }
    }
  }
  for (const name of pkg.names()) if (name.startsWith('word/media/') && !targets.has(name)) out.push(name);
  return out.sort();
}

/**
 * Differences in content an operation did not touch: parts it should not have rewritten, and blocks that are not
 * the same XML. `touched` says which body blocks the operation was allowed to change, by their index before.
 */
export function untouchedDifferences(
  before: Buffer,
  after: Buffer,
  options: { changedParts: string[]; touched?: (blockIndex: number) => boolean },
): string[] {
  const [a, b] = [new Package(before), new Package(after)];
  const out: string[] = [];
  for (const name of a.names()) {
    if (options.changedParts.includes(name)) continue;
    const [x, y] = [a.bytes(name)!, b.bytes(name)];
    if (!y) out.push(`${name}: removed`);
    else if (!x.equals(y)) out.push(`${name}: bytes changed`);
  }
  for (const name of b.names()) if (!a.names().includes(name) && !options.changedParts.includes(name)) out.push(`${name}: added`);

  const blocks = (pkg: Package) => {
    const canon = new Canonicaliser(pkg, false);
    return children(child(pkg.xml('word/document.xml')!, 'body')!).map((el) => JSON.stringify(canon.element(el, 'word/document.xml')));
  };
  const remaining = blocks(b);
  blocks(a).forEach((block, index) => {
    if (options.touched?.(index)) return;
    const found = remaining.indexOf(block);
    if (found === -1) out.push(`block ${index} changed: ${block.slice(0, 200)}`);
    else remaining.splice(found, 1);
  });
  return out;
}

interface Format { text: string; format: string }
export type Shape =
  | { kind: 'paragraph'; style: string; align: string; runs: Format[] }
  | { kind: 'table'; grid: number[]; rows: Array<Array<{ span: number; vMerge: string; blocks: Shape[] }>> };

const VISIBLE_RUN_PROPERTIES = ['b', 'i', 'u', 'strike', 'caps', 'vanish', 'sz', 'color', 'highlight', 'rFonts', 'vertAlign', 'shd'];

function runShapes(paragraph: XmlElement): Format[] {
  const runs: Format[] = [];
  const visit = (el: XmlElement) => {
    if (el.localName === 'del' || el.localName === 'moveFrom') return;
    if (el.localName !== 'r') {
      for (const kid of children(el)) if (kid.localName !== 'pPr') visit(kid);
      return;
    }
    const rPr = child(el, 'rPr');
    const format = (rPr ? children(rPr) : [])
      .filter((p) => VISIBLE_RUN_PROPERTIES.includes(p.localName))
      .map((p) => `${p.localName}=${attributes(p).map((x) => x.value).sort().join('/')}`)
      .sort()
      .join(' ');
    let text = '';
    for (const kid of children(el)) {
      if (kid.localName === 't') text += kid.textContent ?? '';
      else if (kid.localName === 'tab') text += '\t';
      else if (kid.localName === 'br') text += wattr(kid, 'type') === 'page' ? '\f' : '\n';
      else if (['drawing', 'footnoteReference', 'endnoteReference', 'sym'].includes(kid.localName)) text += `[${kid.localName}]`;
    }
    if (!text) return;
    const last = runs[runs.length - 1];
    if (last && last.format === format) last.text += text;
    else runs.push({ text, format });
  };
  visit(paragraph);
  return runs;
}

function blockShapes(container: XmlElement): Shape[] {
  const out: Shape[] = [];
  for (const el of children(container)) {
    if (el.localName === 'sdt') out.push(...blockShapes(child(el, 'sdtContent') ?? el));
    if (el.localName === 'p') {
      const pPr = child(el, 'pPr');
      out.push({
        kind: 'paragraph',
        style: wattr(pPr && child(pPr, 'pStyle'), 'val') ?? '',
        align: wattr(pPr && child(pPr, 'jc'), 'val') ?? '',
        runs: runShapes(el),
      });
    }
    if (el.localName === 'tbl') {
      const grid = child(el, 'tblGrid');
      out.push({
        kind: 'table',
        grid: (grid ? children(grid) : []).filter((g) => g.localName === 'gridCol').map((g) => Number(wattr(g, 'w') ?? 0)),
        rows: children(el)
          .filter((tr) => tr.localName === 'tr')
          .map((tr) =>
            children(tr)
              .filter((tc) => tc.localName === 'tc')
              .map((tc) => {
                const tcPr = child(tc, 'tcPr');
                const merge = tcPr && child(tcPr, 'vMerge');
                return {
                  span: Number(wattr(tcPr && child(tcPr, 'gridSpan'), 'val') ?? 1),
                  vMerge: merge ? (wattr(merge, 'val') ?? 'continue') : '',
                  blocks: blockShapes(tc),
                };
              }),
          ),
      });
    }
  }
  return out;
}

/** What a reader sees of the body: paragraphs with visible formatting, tables with their merge shape and widths. */
export function visibleShape(buffer: Buffer): Shape[] {
  return blockShapes(child(new Package(buffer).xml('word/document.xml')!, 'body')!);
}

/** Differences a reader would see. Column widths within `widthTolerance` twips (20 = 1 pt) are equal. */
export function shapeDifferences(expected: Buffer, actual: Buffer, widthTolerance = 20): string[] {
  const out: string[] = [];
  const compare = (a: Shape[], b: Shape[], path: string) => {
    if (a.length !== b.length) out.push(`${path}: ${a.length} blocks became ${b.length}`);
    for (let i = 0; i < Math.min(a.length, b.length); i++) {
      const [x, y, here] = [a[i], b[i], `${path}[${i}]`];
      if (x.kind === 'paragraph' && y.kind === 'paragraph') {
        if (JSON.stringify(x) !== JSON.stringify(y)) out.push(`${here}: ${JSON.stringify(x)} became ${JSON.stringify(y)}`);
      } else if (x.kind === 'table' && y.kind === 'table') {
        if (x.grid.length !== y.grid.length || x.grid.some((w, c) => Math.abs(w - y.grid[c]) > widthTolerance)) {
          out.push(`${here}: columns ${x.grid.join(',')} became ${y.grid.join(',')}`);
        }
        if (x.rows.length !== y.rows.length) out.push(`${here}: ${x.rows.length} rows became ${y.rows.length}`);
        x.rows.forEach((row, r) => {
          const other = y.rows[r];
          if (!other) return;
          const merge = (cells: typeof row) => cells.map((c) => `${c.span}${c.vMerge && `:${c.vMerge}`}`).join(' ');
          if (merge(row) !== merge(other)) out.push(`${here} row ${r}: cells ${merge(row)} became ${merge(other)}`);
          else row.forEach((cell, c) => compare(cell.blocks, other[c].blocks, `${here} row ${r} cell ${c}`));
        });
      } else {
        out.push(`${here}: ${x.kind} became ${y.kind}`);
      }
    }
  };
  compare(visibleShape(expected), visibleShape(actual), 'body');
  return out;
}
