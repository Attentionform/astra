import { createWordElement } from '../ooxml/ns';
import { textWidthTwipsOf } from './chart-size';
import { percentOf, sidesOf } from '../page/size';
import { placeholderOf, oneNamedPlace, SLOT_BOOKMARK_PREFIX, type PlaceholderMark } from './placeholder';
import { allocateNextBookmarkId } from '../manipulators/relationships';
import { characterOf, isRemoved, runText } from '../ooxml/paragraph-text';
import { takeRevisionId } from '../ooxml/revision-ids';
import { renumberSplitRuns } from '../ooxml/run-model';
import { DocumentAST, Node } from '../ast';
import { BaseOperation, createTextElement, validateVersion, findNode } from './base';
import { cellsInRange, parseCellRange } from './table-range';
import { cellParagraphs } from '../ooxml/cell-paragraphs';
import { runInNewContext } from 'node:vm';
import { RPR_CHILD_ORDER, PPR_CHILD_ORDER, PBDR_CHILD_ORDER, appendInSchemaOrder, sortChildrenBySchema } from '../ooxml/schema-order';
import { parseFontSize, requireTwips } from '../operation-schema';
import { toError } from '../errors';
import { closestNames, KEY_WORDS } from '../operation-hints';
import { requireBorderLine, requireBorderSize, requireBorderSpace, requireColour } from './colour';

/** One border of a paragraph: line style, width in eighths of a point, colour, and distance to the text in points. */
export type ParagraphBorder = { style?: string; sz?: number; color?: string; space?: number };

/** One tab stop: how far from the left margin, how the text sits at it, and what fills the space before it. */
export type TabStop = { position: number | string; align?: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear'; leader?: 'none' | 'dot' | 'hyphen' | 'underscore' | 'middleDot' };

/** The first child of this name, so that a tracked change or the paragraph mark's own properties are not taken for it. */
const childNamed = (parent: Element, tag: string): Element | undefined =>
  Array.from(parent.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);

/** Twips of a length that may be negative, as letter spacing is. */
const signedTwips = (name: string, value: number | string): number => {
  if (typeof value === 'number' && value < 0) return -requireTwips(name, -value);
  return typeof value === 'string' && value.startsWith('-') ? -requireTwips(name, value.slice(1)) : requireTwips(name, value);
};

/**
 * The formatting that a style operation can set. A `null` for a paragraph flag removes the setting, so that the paragraph style applies again.
 */
export interface StyleProperties {
  /** The id of a character style for the runs; set by namedStyle apply, not by callers of style. */
  characterStyle?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  doubleStrikethrough?: boolean;
  vertAlign?: 'superscript' | 'subscript' | 'baseline';
  alignment?: 'left' | 'center' | 'right' | 'both' | 'justify';
  color?: string;       // hex without '#', e.g. '000000', 'FF0000'
  fontSize?: number | string;    // half-points (w:sz units, ECMA-376 file truth); points only via "Npt" strings
  sz?: number | string;          // half-points (w:sz units); points only via "Npt" strings
  fontFamily?: string;  // e.g. 'Arial', 'Times New Roman'
  highlight?: string;   // OOXML highlight colors: 'yellow', 'green', 'cyan', 'magenta', 'blue', 'red', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'black', 'none'
  lineSpacing?: number | string; // in 240ths of a line (240 = 1.0x, 480 = 2.0x), or a height such as "12pt"
  lineRule?: 'auto' | 'exact' | 'atLeast';
  spacingBefore?: number | string; // in DXA (20 DXA = 1pt, 240 DXA = 12pt)
  spacingAfter?: number | string;  // in DXA (20 DXA = 1pt, 120 DXA = 6pt)
  indentLeft?: number | string;    // in DXA
  indentRight?: number | string;   // in DXA
  indentFirstLine?: number | string; // in DXA
  indentHanging?: number | string;   // in DXA
  borderBottom?: ParagraphBorder;
  borderTop?: ParagraphBorder;
  borderLeft?: ParagraphBorder;
  borderRight?: ParagraphBorder;
  borderBox?: ParagraphBorder;
  /** Set inside the operation only: with `match`, a box and a background go on the words, as Word puts them on selected text. */
  runBox?: ParagraphBorder;
  runFill?: string;
  /** The background of the paragraph, a colour, or 'none' to remove it. */
  fill?: string;
  /** Show the letters as capitals. false turns it off, over the style too. */
  caps?: boolean;
  /** Show small letters as small capitals. false turns it off, over the style too. */
  smallCaps?: boolean;
  /** Space added between letters, in twips or a string in points; negative draws them closer. */
  letterSpacing?: number | string;
  /** The tab stops of the paragraph, in place of those it had; [] removes them. */
  tabStops?: TabStop[];
  /** Paragraph flags: true = on, false = explicitly off (overrides the paragraph style), null = remove the direct setting so the style applies again. */
  keepWithNext?: boolean | null;
  keepLines?: boolean | null;
  pageBreakBefore?: boolean | null;
  /** Ignore the space between paragraphs of the same style (list items use it). */
  contextualSpacing?: boolean | null;
  // Word-level span gate: when set, run props apply only to the matched
  // substring (via in-place run splitting); paragraph props still apply
  // paragraph-wide. Omitted = legacy whole-node styling.
  match?: string;
  matchAll?: boolean;   // default false (first occurrence only)
  matchCase?: boolean;  // default true (case-sensitive)
  /** `match` is a regular expression. */
  regex?: boolean;
}

/**
 * Change the formatting of one or more nodes: bold, italic, colour, size, alignment and spacing (`action: 'style'`). The properties may be given at the top level, in `properties` or in `params`.
 */
export interface StyleOperation extends BaseOperation, StyleProperties {
  action: 'style';
  target: string | string[];
  properties?: StyleProperties;
  params?: StyleProperties;
}

/**
 * Per-run property applier shared by the legacy whole-node path and the
 * word-level span path. Statement-for-statement identical to the former
 * inline loop body, so match-omitted output bytes cannot drift.
 */
/** `w:line` and `w:lineRule` for a line spacing: a multiple of a line, or a height in twips. */
function lineHeight(props: StyleProperties): { line: number; rule: 'auto' | 'exact' | 'atLeast' } {
  const points = typeof props.lineSpacing === 'string' ? /^(\d+(?:\.\d+)?)pt$/.exec(props.lineSpacing)?.[1] : undefined;
  const line = points !== undefined ? Math.round(Number(points) * 20) : Number(props.lineSpacing);
  const rule = props.lineRule ?? (points !== undefined ? 'exact' : 'auto');
  if (!Number.isFinite(line) || line <= 0) {
    throw toError('E_VALIDATION', `lineSpacing ${JSON.stringify(props.lineSpacing)} is not a line spacing`, 'give 240ths of a line (240 is single) or a height such as "12pt".');
  }
  if (points !== undefined && rule === 'auto') {
    throw toError('E_VALIDATION', 'lineRule "auto" counts in lines, and a height in points was given', 'leave lineRule out, or use exact or atLeast.');
  }
  return { line: Math.round(line), rule };
}

/**
 * The size, colour and highlight of the letters of a formula, which a change to the paragraph's text reaches as it does in Word. Weight,
 * slant and font are the formula's own.
 */
function applyMathRunProps(doc: Document, paragraph: Element, props: StyleProperties): void {
  const taken = Object.fromEntries(Object.entries({ fontSize: props.fontSize, sz: props.sz, color: props.color, highlight: props.highlight }).filter(([, value]) => value !== undefined)) as StyleProperties;
  if (Object.keys(taken).length === 0) return;
  for (const run of Array.from(paragraph.getElementsByTagName('m:r'))) {
    if (!Array.from(run.childNodes).some((n) => (n as Element).tagName === 'w:rPr')) {
      // w:rPr stands after m:rPr and before the text.
      run.insertBefore(createWordElement(doc, 'w:rPr'), Array.from(run.childNodes).find((n) => (n as Element).tagName === 'm:t') ?? null);
    }
    applyRunProps(doc, run, taken);
  }
}

export function applyRunProps(doc: Document, run: Element, props: StyleProperties): void {
  let rPr = run.getElementsByTagName('w:rPr')[0];
  if (!rPr) {
    rPr = createWordElement(doc, 'w:rPr');
    run.insertBefore(rPr, run.firstChild);
  }

  const applyBoolProp = (tagName: string, value?: boolean) => {
    if (value === undefined) return;
    const existing = rPr.getElementsByTagName(tagName)[0];
    if (value && !existing) {
      rPr.appendChild(createWordElement(doc, tagName));
    } else if (!value && existing) {
      rPr.removeChild(existing);
    }
  };

  if (props.characterStyle !== undefined) {
    let rStyle = rPr.getElementsByTagName('w:rStyle')[0];
    if (!rStyle) {
      rStyle = createWordElement(doc, 'w:rStyle');
      rPr.insertBefore(rStyle, rPr.firstChild);
    }
    rStyle.setAttribute('w:val', props.characterStyle);
  }

  applyBoolProp('w:b', props.bold);
  applyBoolProp('w:i', props.italic);
  // An underline needs its kind: `w:u` without one draws no line. Switched off it says so, which also beats a style that underlines.
  if (props.underline !== undefined) {
    let underline = rPr.getElementsByTagName('w:u')[0];
    if (!underline) underline = rPr.appendChild(createWordElement(doc, 'w:u')) as Element;
    const kind = underline.getAttribute('w:val');
    if (!props.underline) underline.setAttribute('w:val', 'none');
    else if (!kind || kind === 'none') underline.setAttribute('w:val', 'single');
  }
  applyBoolProp('w:strike', props.strikethrough);
  applyBoolProp('w:dstrike', props.doubleStrikethrough);

  // Capitals and small capitals exclude each other. Off is written as val 0, so that it also holds over a style that turns them on.
  for (const [tag, other, value] of [['w:caps', 'w:smallCaps', props.caps], ['w:smallCaps', 'w:caps', props.smallCaps]] as const) {
    if (value === undefined) continue;
    let el = childNamed(rPr, tag);
    if (!el) {
      el = createWordElement(doc, tag);
      rPr.appendChild(el);
    }
    if (value) {
      el.removeAttribute('w:val');
      const excluded = childNamed(rPr, other);
      if (excluded) rPr.removeChild(excluded);
    } else el.setAttribute('w:val', '0');
  }

  if (props.letterSpacing !== undefined) {
    let spacing = childNamed(rPr, 'w:spacing');
    if (!spacing) {
      spacing = createWordElement(doc, 'w:spacing');
      rPr.appendChild(spacing);
    }
    spacing.setAttribute('w:val', String(signedTwips('letterSpacing', props.letterSpacing)));
  }

  // Vertical Alignment (Superscript / Subscript)
  if (props.vertAlign !== undefined) {
    let vaEl = rPr.getElementsByTagName('w:vertAlign')[0];
    if (props.vertAlign === 'baseline') {
      if (vaEl) rPr.removeChild(vaEl);
    } else {
      if (!vaEl) {
        vaEl = createWordElement(doc, 'w:vertAlign');
        rPr.appendChild(vaEl);
      }
      vaEl.setAttribute('w:val', props.vertAlign);
    }
  }

  // Color
  if (props.color !== undefined && props.color !== null && String(props.color).trim() !== '') {
    const hex = requireColour('color', props.color, { allowAuto: true });
    let colorEl = rPr.getElementsByTagName('w:color')[0];
    if (!colorEl) {
      colorEl = createWordElement(doc, 'w:color');
      rPr.appendChild(colorEl);
    }
    colorEl.setAttribute('w:val', hex);
  }

  // Font Size: bare numbers are half-points (w:sz units, ECMA-376 file
  // truth) on every path; points only via explicit "Npt" strings
  // (parseFontSize converts x2). Matches the replace passthrough.
  const rawSz = props.sz !== undefined ? props.sz : props.fontSize;
  if (rawSz !== undefined && rawSz !== null) {
    const hps = parseFontSize(rawSz);
    if (hps !== undefined) {
      let szEl = rPr.getElementsByTagName('w:sz')[0];
      if (!szEl) {
        szEl = createWordElement(doc, 'w:sz');
        rPr.appendChild(szEl);
      }
      szEl.setAttribute('w:val', String(hps));

      let szCsEl = rPr.getElementsByTagName('w:szCs')[0];
      if (!szCsEl) {
        szCsEl = createWordElement(doc, 'w:szCs');
        rPr.appendChild(szCsEl);
      }
      szCsEl.setAttribute('w:val', String(hps));
    }
  }

  // Font Family
  if (props.fontFamily !== undefined) {
    let rFonts = rPr.getElementsByTagName('w:rFonts')[0];
    if (!rFonts) {
      rFonts = createWordElement(doc, 'w:rFonts');
      rPr.appendChild(rFonts);
    }
    rFonts.setAttribute('w:ascii', props.fontFamily);
    rFonts.setAttribute('w:hAnsi', props.fontFamily);
  }

  // Highlight
  if (props.highlight !== undefined) {
    let hlEl = rPr.getElementsByTagName('w:highlight')[0];
    if (props.highlight === 'none') {
      if (hlEl) rPr.removeChild(hlEl);
    } else {
      if (!hlEl) {
        hlEl = createWordElement(doc, 'w:highlight');
        rPr.appendChild(hlEl);
      }
      hlEl.setAttribute('w:val', props.highlight);
    }
  }

  if (props.runBox !== undefined) {
    const old = childNamed(rPr, 'w:bdr');
    if (old) rPr.removeChild(old);
    const bdr = createWordElement(doc, 'w:bdr');
    bdr.setAttribute('w:val', requireBorderLine('box border style', props.runBox.style));
    bdr.setAttribute('w:sz', String(requireBorderSize('box border sz', props.runBox.sz, 4)));
    bdr.setAttribute('w:space', String(requireBorderSpace('box border space', props.runBox.space, 0)));
    bdr.setAttribute('w:color', props.runBox.color ? requireColour('color', props.runBox.color, { allowAuto: true }) : 'CBD5E1');
    rPr.appendChild(bdr);
  }

  if (props.runFill !== undefined) {
    const old = childNamed(rPr, 'w:shd');
    if (old) rPr.removeChild(old);
    if (props.runFill !== 'none') {
      const shd = createWordElement(doc, 'w:shd');
      shd.setAttribute('w:val', 'clear');
      shd.setAttribute('w:color', 'auto');
      shd.setAttribute('w:fill', requireColour('fill', props.runFill, { allowAuto: true }));
      rPr.appendChild(shd);
    }
  }

  sortChildrenBySchema(rPr, RPR_CHILD_ORDER);
}

/**
 * Resolves match/matchAll/matchCase flat-wins: op.* ?? properties.* ??
 * params.*. A params-nested match must never silently degrade to
 * whole-paragraph styling, and a flat match always wins on conflict.
 */
function resolveMatchOpts(op: StyleOperation): { match: string | undefined; matchAll: boolean; matchCase: boolean; regex: boolean } {
  const flat = op as unknown as Record<string, unknown>;
  const pick = (key: string): unknown => {
    const f = flat[key];
    if (f !== undefined) return f;
    for (const bag of [op.properties, op.params]) {
      if (bag && typeof bag === 'object') {
        const v = (bag as unknown as Record<string, unknown>)[key];
        if (v !== undefined) return v;
      }
    }
    return undefined;
  };
  const rawMatch = pick('match');
  let match: string | undefined;
  if (rawMatch !== undefined) {
    if (typeof rawMatch !== 'string' || rawMatch.length < 1 || rawMatch.length > 1000) {
      throw toError(
        'E_VALIDATION',
        'style \'match\' must be a non-empty string of 1-1000 characters',
        'pass match as the exact substring to style (e.g. { action: \'style\', target: \'<paraId>\', match: \'Riverbend\', bold: true }).'
      );
    }
    match = rawMatch;
  }
  return { match, matchAll: pick('matchAll') === true, matchCase: pick('matchCase') !== false, regex: pick('regex') === true };
}

/**
 * Style keys the applier and the match resolver read: flat on the op, inside
 * `properties`, or inside `params` (all three merge per key). Border entries
 * are style keys too — their config objects carry `sz`/`color` and must not
 * be mistaken for unread nesting.
 */
const READ_STYLE_KEYS = new Set<string>([
  'placeholder',
  'bold', 'italic', 'underline', 'strikethrough', 'doubleStrikethrough',
  'vertAlign', 'color', 'fontSize', 'sz', 'fontFamily', 'highlight',
  'alignment', 'lineSpacing', 'lineRule', 'spacingBefore', 'spacingAfter',
  'indentLeft', 'indentRight', 'indentFirstLine', 'indentHanging',
  'borderBottom', 'borderTop', 'borderLeft', 'borderRight', 'borderBox',
  'fill', 'caps', 'smallCaps', 'letterSpacing', 'tabStops',
  'keepWithNext', 'keepLines', 'pageBreakBefore', 'contextualSpacing',
  'match', 'matchAll', 'matchCase', 'regex',
]);

/** Paragraph flags: `null` is a meaningful value (back to the style's setting), not a mistake. */
const FLAG_KEYS = ['keepWithNext', 'keepLines', 'pageBreakBefore', 'contextualSpacing'] as const;
const FLAG_ELEMENT: Record<(typeof FLAG_KEYS)[number], string> = {
  keepWithNext: 'w:keepNext',
  keepLines: 'w:keepLines',
  pageBreakBefore: 'w:pageBreakBefore',
  contextualSpacing: 'w:contextualSpacing',
};

/** Keys that select text but change nothing on their own. */
const SELECTOR_ONLY_KEYS = new Set<string>(['match', 'matchAll', 'matchCase', 'regex']);

const BORDER_KEYS = ['borderBottom', 'borderTop', 'borderLeft', 'borderRight', 'borderBox'] as const;
const BORDER_CONFIG_KEYS = new Set<string>(['style', 'sz', 'color', 'space']);

/** First style key the op scan finds where the style reader never applies it. */
interface UnreadStyleHit {
  /** Dotted path with array indices, e.g. `params.wrapper[0]`. */
  path: string;
  /** `nested` = style key outside the read locations; `null` = null-valued style key at one; `border` = key a border config never reads. */
  kind: 'nested' | 'null' | 'border';
}

/** First key inside a border config (`borderBox: { ... }`) that the applier never reads. */
function findUnreadBorderConfigKey(owner: unknown, prefix: string): UnreadStyleHit | null {
  if (!owner || typeof owner !== 'object' || Array.isArray(owner)) return null;
  const record = owner as Record<string, unknown>;
  for (const border of BORDER_KEYS) {
    const config = record[border];
    if (!config || typeof config !== 'object' || Array.isArray(config)) continue;
    for (const key of Object.keys(config as Record<string, unknown>)) {
      if (!BORDER_CONFIG_KEYS.has(key)) return { path: `${prefix ? `${prefix}.` : ''}${border}.${key}`, kind: 'border' };
    }
  }
  return null;
}

/**
 * Path of the first style key parked where the style op never reads it, or
 * null: a style key anywhere outside the op's flat fields (`properties`/
 * `params` are read there, so their keys are skipped at the op level), inside
 * an object or array nested below any other key — arrays are containers, so
 * a wrapped list reports its indexed path (`params.wrapper[0]`) — or an
 * explicit null value on a style key at a read location (`match` keeps its
 * own non-empty-string refusal). Recognized style keys are never descended
 * into, so border configs stay exempt. Cycle-safe via a visited set and
 * uncapped: ops that reach executeStyle through the engine API are
 * JSON-serializable (measureBatchBytes rejects circular payloads before
 * routing), and a direct cyclic call still terminates.
 */
function findUnreadStyleKeyPath(owner: unknown, prefix: string, skipBagKeys: boolean, insideUnread = false, visited = new Set<object>()): UnreadStyleHit | null {
  if (!owner || typeof owner !== 'object' || visited.has(owner as object)) return null;
  visited.add(owner as object);
  if (Array.isArray(owner)) {
    for (let i = 0; i < owner.length; i++) {
      const hit = findUnreadStyleKeyPath(owner[i], `${prefix}[${i}]`, false, insideUnread, visited);
      if (hit) return hit;
    }
    return null;
  }
  const record = owner as Record<string, unknown>;
  for (const key of Object.keys(record)) {
    const value = record[key];
    const here = prefix ? `${prefix}.${key}` : key;
    if (READ_STYLE_KEYS.has(key)) {
      if (insideUnread) return { path: here, kind: 'nested' };
      if (value === null && key !== 'match' && !(FLAG_KEYS as readonly string[]).includes(key)) return { path: here, kind: 'null' };
      continue;
    }
    if (skipBagKeys && (key === 'properties' || key === 'params')) continue;
    if (!value || typeof value !== 'object') continue;
    if (Array.isArray(value)) {
      const hit = findUnreadStyleKeyPath(value, here, false, true, visited);
      if (hit) return hit;
      continue;
    }
    if (Object.keys(value as Record<string, unknown>).some((k) => READ_STYLE_KEYS.has(k))) return { path: here, kind: 'nested' };
    const deeper = findUnreadStyleKeyPath(value, here, false, true, visited);
    if (deeper) return deeper;
  }
  return null;
}

function unreadStyleKeyError(hit: UnreadStyleHit) {
  const message = hit.kind === 'null'
    ? `style op sets style key "${hit.path}" to null, which applies nothing and would be silently ignored.`
    : hit.kind === 'border'
      ? `style op sets "${hit.path}", but a border config only reads style, sz and color — the key would be silently ignored.`
      : `style op nests style keys under "${hit.path}", which the engine never reads — nested keys would be silently ignored.`;
  return toError(
    'E_VALIDATION',
    message,
    'Pass style keys flat on the op, inside "properties", or inside "params" (all three merge per key), e.g. ' +
      '{ action: \'style\', target: \'<paraId>\', color: \'FF0000\', match: \'Riverbend\' }; pass real values (omit the key instead of null) and retry.'
  );
}

interface MappedRun {
  run: Element;
  text: string;
  start: number;
  end: number;
}

interface MatchSpan {
  start: number;
  end: number;
}

function buildRunMap(pEl: Element): { runs: MappedRun[]; text: string } {
  const els = Array.from(pEl.getElementsByTagName('w:r')) as unknown as Element[];
  const runs: MappedRun[] = [];
  let text = '';
  for (const run of els) {
    // A match is looked for in the text as it reads, without what a tracked change took out.
    const t = isRemoved(run) ? '' : runText(run);
    runs.push({ run, text: t, start: text.length, end: text.length + t.length });
    text += t;
  }
  return { runs, text };
}

/** How long one regular expression may run on one paragraph. */
const PATTERN_TIME_BUDGET_MS = 500;

/** The spans of a regular expression. It runs apart with a time limit, so that a pattern that never finishes cannot hold the caller. */
function patternSpans(text: string, pattern: string, matchCase: boolean, matchAll: boolean): MatchSpan[] {
  let compiled: RegExp;
  try {
    compiled = new RegExp(pattern, matchCase ? 'gu' : 'giu');
  } catch (err) {
    throw toError('E_VALIDATION', `style 'match' is not a valid regular expression (${(err as Error).message}).`, 'Fix the expression, or omit regex to match the words themselves.');
  }
  try {
    const found = runInNewContext('Array.from(text.matchAll(pattern), (m) => [m.index, m.index + m[0].length])', { text, pattern: compiled }, { timeout: PATTERN_TIME_BUDGET_MS }) as [number, number][];
    const spans = Array.from(found, ([start, end]) => ({ start, end })).filter((span) => span.end > span.start);
    return matchAll ? spans : spans.slice(0, 1);
  } catch {
    throw toError('E_QUOTA', 'style: the regular expression took too long and was stopped.', 'Use a simpler pattern.');
  }
}

export function findMatchSpans(text: string, match: string, matchCase: boolean, matchAll: boolean, regex = false): MatchSpan[] {
  // Defensive empty-needle clamp: the schema gate rejects empty matches,
  // but a direct call with matchAll would otherwise spin forever on
  // indexOf('', from) === from with zero advance.
  if (!match || match.length === 0) return [];
  if (regex) return patternSpans(text, match, matchCase, matchAll);
  const hay = matchCase ? text : text.toLowerCase();
  const needle = matchCase ? match : match.toLowerCase();
  const out: MatchSpan[] = [];
  let from = 0;
  for (;;) {
    const idx = hay.indexOf(needle, from);
    if (idx < 0) break;
    out.push({ start: idx, end: idx + needle.length });
    if (!matchAll) break;
    from = idx + needle.length;
  }
  return out;
}

function notFoundError(match: string, nodeId: string, regex = false) {
  return toError(
    'E_NOT_FOUND',
    `text "${match}" not found in node "${nodeId}".`,
    regex
      ? 'check the pattern against the text in inspect_document; ( ) [ ] . * + ? are signs of the pattern, and a literal one takes a backslash.'
      : 'check the paragraph text via inspect_document and retry with an exact matching substring.'
  );
}

function boundaryError(match: string, nodeId: string) {
  return toError(
    'E_VALIDATION',
    `match "${match}" crosses a hyperlink or field boundary in node "${nodeId}".`,
    'pick a match substring that lies fully inside (or outside) the linked text, then retry.'
  );
}

function surrogateError(match: string, nodeId: string) {
  return toError(
    'E_VALIDATION',
    `style 'match' would split a surrogate pair in node "${nodeId}".`,
    'pick a match substring aligned to full characters (keep emoji and paired surrogates intact), then retry.'
  );
}

function isLeadSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isTrailSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

function hasLoneSurrogate(s: string): boolean {
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (isLeadSurrogate(c)) {
      if (i + 1 >= s.length || !isTrailSurrogate(s.charCodeAt(i + 1))) return true;
      i++;
    } else if (isTrailSurrogate(c)) {
      return true;
    }
  }
  return false;
}

/**
 * Refuses a match that would sever a UTF-16 surrogate pair: a lone
 * lead/trail surrogate in the needle, or any span cutting a lead/trail
 * pair apart in the haystack. Runs before any mutation on every path.
 */
function assertSurrogateSafe(text: string, match: string, spans: MatchSpan[], nodeId: string): void {
  if (hasLoneSurrogate(match)) throw surrogateError(match, nodeId);
  for (const s of spans) {
    if (s.start > 0 && isLeadSurrogate(text.charCodeAt(s.start - 1)) && isTrailSurrogate(text.charCodeAt(s.start))) {
      throw surrogateError(match, nodeId);
    }
    if (s.end < text.length && isLeadSurrogate(text.charCodeAt(s.end - 1)) && isTrailSurrogate(text.charCodeAt(s.end))) {
      throw surrogateError(match, nodeId);
    }
  }
}

/**
 * Runs overlapped by a span; fails closed when the span is absent or spans
 * runs under different containers (hyperlink/field boundary cross).
 */
function spanRuns(runs: MappedRun[], span: MatchSpan, nodeId: string, match: string): MappedRun[] {
  // Removed runs have no text; one that lies inside the span must not count as a boundary.
  const touched = runs.filter((r) => r.start < span.end && r.end > span.start && !isRemoved(r.run));
  if (touched.length === 0) throw notFoundError(match, nodeId);
  const anchor: unknown = touched[0].run.parentNode;
  if (touched.some((t) => (t.run.parentNode as unknown) !== anchor)) throw boundaryError(match, nodeId);
  return touched;
}

function directRPr(run: Element): Element | null {
  const kids = run.childNodes;
  for (let i = 0; i < kids.length; i++) {
    const c = kids[i] as unknown as Element;
    if (c && c.nodeType === 1 && c.tagName === 'w:rPr') return c;
  }
  return null;
}

/** Fresh run shell: copied run attributes + cloned rPr, no content. */
function cloneRunShell(doc: Document, src: Element): Element {
  const nu = createWordElement(doc, 'w:r');
  const attrs = src.attributes;
  if (attrs) {
    for (let i = 0; i < attrs.length; i++) {
      const at = attrs.item(i);
      if (at) nu.setAttribute(at.name, at.value);
    }
  }
  const pr = directRPr(src);
  if (pr) nu.appendChild(pr.cloneNode(true));
  return nu;
}

/**
 * Splits a run in place at local text cuts (ascending offsets strictly
 * inside the run text). Content redistribute: wholly-inside w:t nodes move
 * untouched; straddling w:t text splits via fresh whitespace-preserving
 * w:t pieces; tabs/breaks ride atomically; w:rPr is cloned per segment,
 * never moved. Returns the segments in order with the matched one marked.
 * Sibling runs are never merged: middle-run formatting survives.
 */
function partitionRun(
  doc: Document,
  runEl: Element,
  cuts: number[],
  matchedSeg: number,
  nextId: () => number
): { segments: Element[]; matched: Element } {
  const kids = Array.from(runEl.childNodes);
  const lens = kids.map((k) => (k.nodeType === 1 ? characterOf(k as unknown as Element)?.length ?? 0 : 0));
  const total = lens.reduce((a, b) => a + b, 0);
  const edges = [0, ...cuts.filter((c) => c > 0 && c < total).sort((a, b) => a - b), total]
    .filter((b, i, arr) => i === 0 || b !== arr[i - 1]);
  const buckets: ChildNode[][] = edges.slice(0, -1).map(() => []);
  const segOf = (pos: number): number => {
    let s = 0;
    for (let i = 1; i < edges.length - 1; i++) {
      if (edges[i] <= pos) s = i;
    }
    return s;
  };
  let cum = 0;
  for (let k = 0; k < kids.length; k++) {
    const node = kids[k] as unknown as Element;
    if (node.nodeType === 1 && node.tagName === 'w:rPr') continue;
    const len = lens[k];
    if (node.nodeType === 1 && node.tagName === 'w:t' && len > 0) {
      let off = 0;
      while (off < len) {
        const seg = segOf(cum);
        const take = Math.min(len - off, edges[seg + 1] - cum);
        const piece = (node.textContent || '').substring(off, off + take);
        if (piece.length > 0) buckets[seg].push(createTextElement(doc, piece));
        off += take;
        cum += take;
      }
      continue;
    }
    buckets[segOf(cum)].push(kids[k]);
    cum += len;
  }
  const parent = runEl.parentNode;
  if (!parent || buckets.every((b) => b.length === 0)) return { segments: [runEl], matched: runEl };
  const segments: Element[] = [];
  for (const bucket of buckets) {
    if (bucket.length === 0) continue;
    const shell = cloneRunShell(doc, runEl);
    for (const n of bucket) shell.appendChild(n);
    segments.push(shell);
  }
  if (segments.length === 0) return { segments: [runEl], matched: runEl };
  for (const s of segments) parent.insertBefore(s, runEl);
  parent.removeChild(runEl);
  renumberSplitRuns(segments, nextId);
  const clamped = Math.min(Math.max(matchedSeg, 0), segments.length - 1);
  return { segments, matched: segments[clamped] };
}

function applySingleSpan(
  doc: Document,
  runs: MappedRun[],
  span: MatchSpan,
  props: StyleProperties,
  nodeId: string,
  match: string,
  nextId: () => number
): void {
  const touched = spanRuns(runs, span, nodeId, match);
  if (touched.length === 1) {
    const t = touched[0];
    const a = span.start - t.start;
    const b = span.end - t.start;
    if (a <= 0 && b >= t.text.length) {
      applyRunProps(doc, t.run, props);
      return;
    }
    const cuts: number[] = [];
    if (a > 0) cuts.push(a);
    if (b < t.text.length) cuts.push(b);
    const { matched } = partitionRun(doc, t.run, cuts, a > 0 ? 1 : 0, nextId);
    applyRunProps(doc, matched, props);
    return;
  }
  const first = touched[0];
  const last = touched[touched.length - 1];
  const headCut = span.start - first.start;
  if (headCut <= 0) {
    applyRunProps(doc, first.run, props);
  } else {
    const { matched } = partitionRun(doc, first.run, [headCut], 1, nextId);
    applyRunProps(doc, matched, props);
  }
  for (let k = 1; k < touched.length - 1; k++) {
    applyRunProps(doc, touched[k].run, props);
  }
  const tailCut = span.end - last.start;
  if (tailCut >= last.text.length) {
    applyRunProps(doc, last.run, props);
  } else {
    const { matched } = partitionRun(doc, last.run, [tailCut], 0, nextId);
    applyRunProps(doc, matched, props);
  }
}

/**
 * Marks the words of `match`, or all the words of the paragraph, as a placeholder: the Placeholder character style, and with a name the bookmark
 * around them that keeps it. `preparePlaceholder` has put the style in the document and checked the name.
 */
export function markPlaceholder(pEl: Element, nodeId: string, mark: PlaceholderMark, words: { match?: string; matchAll?: boolean; matchCase?: boolean }, nextId: () => number): void {
  if (pEl.tagName !== 'w:p') {
    throw toError('E_VALIDATION', `a placeholder goes on the words of a paragraph, and "${nodeId}" is not one`, "target a paragraph id, or a table cell as '<tableId>:r<row>c<col>'.");
  }
  const before = buildRunMap(pEl);
  if (before.text === '') throw toError('E_VALIDATION', `paragraph "${nodeId}" has no words to mark as a placeholder`, 'give it the words a person will replace.');
  applyCharacterStyle(pEl, nodeId, 'Placeholder', words.match === undefined ? {} : words, nextId);
  if (mark.name === undefined) return;
  const span = words.match === undefined ? { start: 0, end: before.text.length } : findMatchSpans(before.text, words.match, words.matchCase !== false, false)[0];
  const runs = buildRunMap(pEl).runs.filter((r) => r.text !== '' && r.start >= span.start && r.end <= span.end).map((r) => r.run);
  const doc = pEl.ownerDocument!;
  const id = String(allocateNextBookmarkId(doc));
  const start = createWordElement(doc, 'w:bookmarkStart');
  start.setAttribute('w:id', id);
  start.setAttribute('w:name', `${SLOT_BOOKMARK_PREFIX}${mark.name}`);
  runs[0].parentNode!.insertBefore(start, runs[0]);
  const end = createWordElement(doc, 'w:bookmarkEnd');
  end.setAttribute('w:id', id);
  const last = runs[runs.length - 1];
  last.parentNode!.insertBefore(end, last.nextSibling);
}

/** Gives the text of a paragraph, or the matched words of it, a character style. */
export function applyCharacterStyle(pEl: Element, nodeId: string, styleId: string, words: { match?: string; matchAll?: boolean; matchCase?: boolean }, nextId: () => number): void {
  const doc = pEl.ownerDocument as Document;
  const props = { characterStyle: styleId } as StyleProperties;
  if (words.match !== undefined) {
    applySpanStyle(doc, pEl, nodeId, props, words.match, words.matchAll === true, words.matchCase !== false, false, true, nextId);
    return;
  }
  for (const run of Array.from(pEl.getElementsByTagName('w:r'))) applyRunProps(doc, run, props);
}

/**
 * Word-level styling: paragraph props ride paragraph-wide (applied by the
 * caller); run props land on the matched span(s) only via in-place run
 * splitting. Cross-container matches refuse before any mutation; spans apply
 * last-first so earlier offsets stay valid.
 */
function applySpanStyle(
  doc: Document,
  pEl: Element,
  nodeId: string,
  props: StyleProperties,
  match: string,
  matchAll: boolean,
  matchCase: boolean,
  regex: boolean,
  hasRunProps: boolean,
  nextId: () => number,
  /** The spans when the caller has matched this paragraph already: styling changes no text. */
  known?: MatchSpan[]
): void {
  if (!pEl || (pEl as Element).tagName !== 'w:p') {
    throw toError(
      'E_VALIDATION',
      `style 'match' only supports paragraph nodes ('w:p'), got '${(pEl as Element)?.tagName || 'unknown'}' for node "${nodeId}".`,
      `Target a paragraph node id from inspect (e.g. { action: 'style', target: '<paraId>', match: '...' }); for text in a table cell, target '<tableId>:r<row>c<col>' (rows and columns count from 1).`
    );
  }
  const first = buildRunMap(pEl);
  const spans = known ?? findMatchSpans(first.text, match, matchCase, matchAll, regex);
  if (spans.length === 0) throw notFoundError(match, nodeId, regex);
  assertSurrogateSafe(first.text, match, spans, nodeId);
  for (const s of spans) spanRuns(first.runs, s, nodeId, match);
  if (!hasRunProps) return;
  const ordered = [...spans].sort((a, b) => b.start - a.start);
  for (const s of ordered) {
    applySingleSpan(doc, buildRunMap(pEl).runs, s, props, nodeId, match, nextId);
  }
}

/** Keys inside `params` or `properties` that the style op does not read, in order of first appearance. */
function unknownStyleBagKeys(op: StyleOperation): string[] {
  const keys: string[] = [];
  for (const bag of [op.params, op.properties]) {
    if (typeof bag !== 'object' || bag === null || Array.isArray(bag)) continue;
    for (const key of Object.keys(bag as Record<string, unknown>)) {
      if (!READ_STYLE_KEYS.has(key) && !keys.includes(key)) keys.push(key);
    }
  }
  return keys;
}

/**
 * One advisory sentence per key inside `params` or `properties` that the style op ignores, with the closest
 * style key when there is one. The op still applies the keys it knows; the sentence tells the caller about the rest.
 */
export function unknownStyleKeyWarnings(op: StyleOperation): string[] {
  return unknownStyleBagKeys(op).map((key) => {
    const near = closestNames(key, [...READ_STYLE_KEYS], KEY_WORDS);
    return `style: "${key}" is not a style key, so it was ignored.${near.length > 0 ? ` Did you mean "${near[0]}"?` : ''}`;
  });
}

/** Whether `el` sits somewhere inside `holder`. */
const isWithin = (el: Element, holder: Element): boolean => {
  for (let node: unknown = el; node; node = (node as Element).parentNode) if (node === holder) return true;
  return false;
};

/**
 * The paragraphs a style on `target` reaches: the target itself, or each paragraph it holds. For a table these are the paragraphs of its
 * own cells, also the empty ones; a table inside a cell keeps its own look.
 */
function paragraphsOf(target: Element): Element[] {
  if (target.tagName === 'w:p') return [target];
  const own = target.tagName === 'w:tbl' ? 1 : 0;
  return (Array.from(target.getElementsByTagName('w:p')) as unknown as Element[]).filter((paragraph) => {
    let tables = 0;
    for (let node = paragraph.parentNode as Element | null; node && node !== target; node = node.parentNode as Element | null) {
      if (node.tagName === 'w:tbl') tables++;
    }
    return tables + own <= 1;
  });
}

/** For a paragraph in a table cell: the cell's side margins and the width left for text, in twips. */
function cellRoomOf(paragraph: Element): { left: number; right: number; width?: number } | undefined {
  let tc = paragraph.parentNode as Element | null;
  while (tc && tc.tagName !== 'w:tc') tc = tc.parentNode as Element | null;
  if (!tc) return undefined;
  let tbl = tc.parentNode as Element | null;
  while (tbl && tbl.tagName !== 'w:tbl') tbl = tbl.parentNode as Element | null;
  const child = (el: Element | null | undefined, name: string): Element | undefined =>
    Array.from(el?.childNodes ?? []).find((node): node is Element => (node as Element).tagName === name);
  const margins = [child(child(tc, 'w:tcPr'), 'w:tcMar'), child(child(tbl, 'w:tblPr'), 'w:tblCellMar')];
  // Word's own margin is 108 twips at each side.
  const side = (name: 'left' | 'right'): number => {
    const found = margins.map((m) => child(m, `w:${name}`) ?? child(m, name === 'left' ? 'w:start' : 'w:end')).find(Boolean);
    const value = Number(found?.getAttribute('w:w') ?? 108);
    return Number.isFinite(value) ? value : 108;
  };
  const left = side('left');
  const right = side('right');
  const tcW = child(child(tc, 'w:tcPr'), 'w:tcW');
  const whole = (tcW?.getAttribute('w:type') ?? 'dxa') === 'dxa' ? Number(tcW?.getAttribute('w:w')) : NaN;
  return { left, right, ...(whole > left + right ? { width: whole - left - right } : {}) };
}

/**
 * Writes the paragraph properties of `props` into a `w:pPr` (that of a paragraph, or of a style): alignment, spacing, indents, borders, fill, tab stops
 * and the paragraph flags. `indent` turns an indent value into twips, which depends on where the paragraph is (a page, a table cell); a style has no
 * place, so it passes a function that takes lengths only.
 */
export function applyParagraphProps(
  doc: Document,
  pPr: Element,
  props: StyleProperties,
  indent: (name: string, value: unknown, margin?: 'left' | 'right') => string
): void {
  if (props.alignment) {
    let jc = pPr.getElementsByTagName('w:jc')[0];
    if (!jc) {
      jc = createWordElement(doc, 'w:jc');
      appendInSchemaOrder(pPr, jc, PPR_CHILD_ORDER);
    }
    let alignVal = props.alignment;
    if ((alignVal as string) === 'justify') alignVal = 'both';
    jc.setAttribute('w:val', alignVal);
  }

  if (props.lineRule !== undefined && props.lineSpacing === undefined) {
    throw toError('E_VALIDATION', 'lineRule says how to read lineSpacing, which is not given', 'give lineSpacing too.');
  }

  // Paragraph Spacing (<w:spacing w:line="..." w:lineRule="..." w:before="..." w:after="..."/>)
  if (props.lineSpacing !== undefined || props.spacingBefore !== undefined || props.spacingAfter !== undefined) {
    let sp = childNamed(pPr, 'w:spacing');
    if (!sp) {
      sp = createWordElement(doc, 'w:spacing');
      appendInSchemaOrder(pPr, sp, PPR_CHILD_ORDER);
    }
    if (props.lineSpacing !== undefined) {
      const { line, rule } = lineHeight(props);
      sp.setAttribute('w:line', String(line));
      sp.setAttribute('w:lineRule', rule);
    }
    if (props.spacingBefore !== undefined) {
      sp.setAttribute('w:before', String(requireTwips('spacingBefore', props.spacingBefore)));
    }
    if (props.spacingAfter !== undefined) {
      sp.setAttribute('w:after', String(requireTwips('spacingAfter', props.spacingAfter)));
    }
  }

  // Paragraph Indentation (<w:ind w:left="..." w:right="..." w:firstLine="..." w:hanging="..."/>)
  if (props.indentLeft !== undefined || props.indentRight !== undefined || props.indentFirstLine !== undefined || props.indentHanging !== undefined) {
    let ind = pPr.getElementsByTagName('w:ind')[0];
    if (!ind) {
      ind = createWordElement(doc, 'w:ind');
      appendInSchemaOrder(pPr, ind, PPR_CHILD_ORDER);
    }
    if (props.indentLeft !== undefined) ind.setAttribute('w:left', indent('indentLeft', props.indentLeft, 'left'));
    if (props.indentRight !== undefined) ind.setAttribute('w:right', indent('indentRight', props.indentRight, 'right'));
    if (props.indentFirstLine !== undefined) ind.setAttribute('w:firstLine', indent('indentFirstLine', props.indentFirstLine));
    if (props.indentHanging !== undefined) ind.setAttribute('w:hanging', indent('indentHanging', props.indentHanging));
  }

  // Paragraph Borders (<w:pBdr><w:bottom .../><w:top .../></w:pBdr>)
  const hasBorders = props.borderBottom !== undefined || props.borderTop !== undefined || props.borderLeft !== undefined || props.borderRight !== undefined || props.borderBox !== undefined;
  if (hasBorders) {
    let pBdr = pPr.getElementsByTagName('w:pBdr')[0];
    if (!pBdr) {
      pBdr = createWordElement(doc, 'w:pBdr');
      appendInSchemaOrder(pPr, pBdr, PPR_CHILD_ORDER);
    }

    const applyBdr = (side: string, config?: ParagraphBorder) => {
      if (!config) return;
      let el = pBdr.getElementsByTagName(`w:${side}`)[0];
      if (!el) {
        el = createWordElement(doc, `w:${side}`);
        appendInSchemaOrder(pBdr, el, PBDR_CHILD_ORDER);
      }
      el.setAttribute('w:val', requireBorderLine(`${side} border style`, config.style));
      el.setAttribute('w:sz', String(requireBorderSize(`${side} border sz`, config.sz, 12)));
      el.setAttribute('w:space', String(requireBorderSpace(`${side} border space`, config.space, 1)));
      el.setAttribute('w:color', config.color ? requireColour('color', config.color, { allowAuto: true }) : 'CBD5E1');
    };

    if (props.borderBox) {
      applyBdr('top', props.borderBox);
      applyBdr('bottom', props.borderBox);
      applyBdr('left', props.borderBox);
      applyBdr('right', props.borderBox);
    }
    applyBdr('bottom', props.borderBottom);
    applyBdr('top', props.borderTop);
    applyBdr('left', props.borderLeft);
    applyBdr('right', props.borderRight);
  }

  if (props.fill !== undefined) {
    const old = childNamed(pPr, 'w:shd');
    if (old) pPr.removeChild(old);
    if (props.fill !== 'none') {
      const shd = createWordElement(doc, 'w:shd');
      shd.setAttribute('w:val', 'clear');
      shd.setAttribute('w:color', 'auto');
      shd.setAttribute('w:fill', requireColour('fill', props.fill, { allowAuto: true }));
      appendInSchemaOrder(pPr, shd, PPR_CHILD_ORDER);
    }
  }

  if (props.tabStops !== undefined) {
    const old = childNamed(pPr, 'w:tabs');
    if (old) pPr.removeChild(old);
    const stops = props.tabStops
      .map((stop) => ({ ...stop, twips: signedTwips('tabStops position', stop.position) }))
      .sort((a, b) => a.twips - b.twips);
    if (stops.length > 0) {
      const tabs = createWordElement(doc, 'w:tabs');
      for (const stop of stops) {
        const tab = createWordElement(doc, 'w:tab');
        tab.setAttribute('w:val', stop.align ?? 'left');
        if (stop.leader && stop.leader !== 'none') tab.setAttribute('w:leader', stop.leader);
        tab.setAttribute('w:pos', String(stop.twips));
        tabs.appendChild(tab);
      }
      appendInSchemaOrder(pPr, tabs, PPR_CHILD_ORDER);
    }
  }

  // Paragraph flags: on = element, off = element with val 0, null = no direct setting.
  for (const key of FLAG_KEYS) {
    const value = props[key];
    if (value === undefined) continue;
    const tag = FLAG_ELEMENT[key];
    let el = pPr.getElementsByTagName(tag)[0];
    if (value === null) {
      if (el) el.parentNode?.removeChild(el);
      continue;
    }
    if (!el) {
      el = createWordElement(doc, tag);
      appendInSchemaOrder(pPr, el, PPR_CHILD_ORDER);
    }
    if (value) el.removeAttribute('w:val');
    else el.setAttribute('w:val', '0');
  }
  sortChildrenBySchema(pPr, PPR_CHILD_ORDER);
}

/** What one target of a style reaches. */
interface StyleSpot {
  target: string;
  node: Node;
  xml: Element;
  paragraphs: Element[];
  /** The paragraphs with a match, when the style has one. */
  matched: Element[];
}

/** A node or cell address, or a row, column or block of cells of a table. */
function spotOf(ast: DocumentAST, target: string, expectedVersion: StyleOperation['expectedVersion']): StyleSpot {
  const range = parseCellRange(target);
  const node = findNode(ast, range ? range.tableId : target);
  const xml = node?.xml as Element | undefined;
  if (!node || !xml || (range && xml.tagName !== 'w:tbl')) throw new Error(`Node ${target} not found`);
  validateVersion(node, expectedVersion);
  const paragraphs = range ? cellsInRange(xml, range, target).flatMap((cell) => cellParagraphs(cell.tc)) : paragraphsOf(xml);
  return { target, node, xml, paragraphs, matched: [] };
}

export function executeStyle(op: StyleOperation, ast: DocumentAST): void {
  const targets = Array.isArray(op.target) ? op.target : [op.target];
  if (targets.length === 0 || !targets[0]) throw new Error("Style operation requires a target");

  // Silent-ignore gate: style keys are read from the op's flat fields,
  // `properties`, and `params` only. Keys parked anywhere else (e.g. a
  // params-nested params bag) would be quietly dropped, so refuse before any
  // target is resolved or mutated.
  const unread = findUnreadStyleKeyPath(op, '', true) ??
    findUnreadStyleKeyPath(op.properties, 'properties', false) ??
    findUnreadStyleKeyPath(op.params, 'params', false);
  if (unread) throw unreadStyleKeyError(unread);
  const unreadBorder = findUnreadBorderConfigKey(op, '') ??
    findUnreadBorderConfigKey(op.properties, 'properties') ??
    findUnreadBorderConfigKey(op.params, 'params');
  if (unreadBorder) throw unreadStyleKeyError(unreadBorder);

  // Per-key flat-wins merge (params < properties < flat), mirroring
  // resolveMatchOpts: mixed bags merge instead of one whole bag winning.
  const props: StyleProperties = {
    ...(op.params || {}),
    ...(op.properties || {}),
    ...((op as unknown as StyleProperties) || {}),
  };
  const matchOpts = resolveMatchOpts(op);

  for (const key of FLAG_KEYS) {
    const value = (props as Record<string, unknown>)[key];
    if (value !== undefined && value !== null && typeof value !== 'boolean') {
      throw toError('E_VALIDATION', `style ${key} must be true, false or null (got ${JSON.stringify(value)}).`, `Pass ${key}: true to turn it on, false to turn it off, or null to go back to the paragraph style's setting.`);
    }
  }

  // Nothing-to-apply gate: match/matchAll/matchCase only select text, so an op
  // with no real style key would report success while changing nothing.
  const sentinel = props as unknown as Record<string, unknown>;
  const appliesSomething = [...READ_STYLE_KEYS].some(
    (key) => !SELECTOR_ONLY_KEYS.has(key) && sentinel[key] !== undefined && (sentinel[key] !== null || (FLAG_KEYS as readonly string[]).includes(key))
  );
  if (!appliesSomething) {
    const unknownKeys = unknownStyleBagKeys(op);
    const suggestions: string[] = [];
    for (const key of unknownKeys) {
      const near = closestNames(key, [...READ_STYLE_KEYS], KEY_WORDS);
      if (near.length > 0) suggestions.push(`"${key}" (did you mean "${near[0]}"?)`);
    }
    const hint = suggestions.length > 0 ? ` Unknown key in params: ${suggestions.join(', ')}.` : '';
    const remedyHint = suggestions.length > 0
      ? ` Did you mean "${closestNames(unknownKeys[0], [...READ_STYLE_KEYS], KEY_WORDS)[0]}"?`
      : '';
    throw toError(
      'E_VALIDATION',
      `style op sets no style property, so nothing would change.${hint}`,
      `Pass at least one style key (for example bold, color, fontSize or alignment) flat on the op, inside "properties", or inside "params"; match, matchAll, matchCase and regex only select text.${remedyHint}`
    );
  }

  // Run-props presence gate (shared by pre-validation and the apply pass).
  const hasRunProps = props.bold !== undefined ||
    props.italic !== undefined ||
    props.underline !== undefined ||
    props.strikethrough !== undefined ||
    props.doubleStrikethrough !== undefined ||
    props.vertAlign !== undefined ||
    props.color !== undefined ||
    props.fontSize !== undefined ||
    props.sz !== undefined ||
    props.fontFamily !== undefined ||
    props.highlight !== undefined ||
    props.caps !== undefined ||
    props.smallCaps !== undefined ||
    props.letterSpacing !== undefined;

  // With `match` a box and a background are the words' own, as when Word has them selected. The other paragraph keys, one side of a
  // border among them, have no such form and go to the paragraph.
  let runLook: StyleProperties | undefined;
  if (matchOpts.match !== undefined && (props.borderBox !== undefined || props.fill !== undefined)) {
    runLook = { runBox: props.borderBox, runFill: props.fill };
    props.borderBox = undefined;
    props.fill = undefined;
  }

  const mark = placeholderOf(op);
  if (mark?.name !== undefined && targets.length > 1) throw oneNamedPlace(mark.name);

  // KILL-1 atomicity gate: when `match` is set, every target's spans
  // (presence + hyperlink/field boundary checks) validate BEFORE any pPr
  // or run mutation on any target, so a miss/boundary/non-paragraph
  // refusal leaves zero bytes touched. Success paths re-enter the same
  // checks inside applySpanStyle and behave identically.
  const spots = targets.map((target) => spotOf(ast, target, op.expectedVersion));
  // Each paragraph is matched once: a regular expression runs apart with a time limit, which costs something each time.
  const matches = new Map<Element, MatchSpan[]>();
  if (matchOpts.match !== undefined) {
    const { match, matchAll, matchCase, regex } = matchOpts;
    for (const spot of spots) {
      const doc = spot.xml.ownerDocument;
      if (!doc) continue;
      const found = spot.paragraphs.filter((p) => {
        if (!matches.has(p)) matches.set(p, findMatchSpans(buildRunMap(p).text, match, matchCase, matchAll, regex));
        return matches.get(p)!.length > 0;
      });
      // Without matchAll the first occurrence of the target is styled, not the first of each paragraph in it.
      spot.matched = matchAll ? found : found.slice(0, 1);
      if (spot.matched.length === 0) throw notFoundError(match, spot.target, regex);
      for (const paragraph of spot.matched) {
        const map = buildRunMap(paragraph);
        const spans = matches.get(paragraph)!;
        assertSurrogateSafe(map.text, match, spans, spot.target);
        for (const s of spans) spanRuns(map.runs, s, spot.target, match);
        if (mark?.name !== undefined && (spans.length > 1 || spot.matched.length > 1)) throw oneNamedPlace(mark.name);
      }
    }
  }

  for (const spot of spots) {
    const targetNode = spot.node;
    const doc = spot.xml.ownerDocument;
    if (!doc) continue;

    // Apply Paragraph Properties (Alignment, Spacing, Indentation, Borders)
    const hasBorders = props.borderBottom !== undefined ||
      props.borderTop !== undefined ||
      props.borderLeft !== undefined ||
      props.borderRight !== undefined ||
      props.borderBox !== undefined;

    const hasPPr = props.alignment ||
      props.lineSpacing !== undefined ||
      props.lineRule !== undefined ||
      props.spacingBefore !== undefined ||
      props.spacingAfter !== undefined ||
      props.indentLeft !== undefined ||
      props.indentRight !== undefined ||
      props.indentFirstLine !== undefined ||
      props.indentHanging !== undefined ||
      hasBorders ||
      props.fill !== undefined ||
      props.tabStops !== undefined ||
      FLAG_KEYS.some((k) => props[k] !== undefined);

    // A table (or another holder of paragraphs) has no paragraph properties of its own: they go to the paragraphs in it,
    // and with `match` to those that hold the words.
    const paragraphs = matchOpts.match !== undefined ? spot.matched : spot.paragraphs;

    if (hasPPr) {
      const page = ast.sections.find((section) => section.nodes.some((node) => isWithin(spot.xml, node.xml as unknown as Element)))?.pageSetup;
      for (const paragraph of paragraphs) {
        let pPr = childNamed(paragraph, 'w:pPr');
        if (!pPr) {
          pPr = createWordElement(doc, 'w:pPr');
          paragraph.insertBefore(pPr, paragraph.firstChild);
        }
        // Percent and 'margin' indents depend on where this paragraph stands: the page, or its own cell.
        const cell = cellRoomOf(paragraph);
        applyParagraphProps(doc, pPr, props, (name, value, margin) => {
          // In a cell the text already stands the cell's own margin in, so that much less takes it to the page margin.
          if (value === 'margin' && margin) return String(Math.max(0, sidesOf(page)[margin] - (cell?.[margin] ?? 0)));
          const share = percentOf(value, name);
          return String(share === undefined ? requireTwips(name, value) : Math.round(((cell?.width ?? textWidthTwipsOf(page)) * share) / 100));
        });
        if (!pPr.firstChild) paragraph.removeChild(pPr);
      }
    }

    // Apply Run Properties (Bold, Italic, Underline, Strikethrough, Color, FontSize, FontFamily, Highlight, VertAlign)
    if (matchOpts.match !== undefined) {
      for (const paragraph of spot.matched) {
        applySpanStyle(doc, paragraph, spot.target, { ...props, ...runLook }, matchOpts.match, matchOpts.matchAll, matchOpts.matchCase, matchOpts.regex, hasRunProps || runLook !== undefined, () => takeRevisionId(ast), matches.get(paragraph));
      }
    } else if (hasRunProps) {
      for (const paragraph of paragraphs) {
        for (const run of Array.from(paragraph.getElementsByTagName('w:r'))) applyRunProps(doc, run as unknown as Element, props);
        applyMathRunProps(doc, paragraph, props);
      }
    }

    if (mark) markPlaceholder(targetNode.xml as unknown as Element, targetNode.id, mark, matchOpts, () => takeRevisionId(ast));

    targetNode.version += 1;
  }
}

