/**
 * Line-based `style-guide.md` parser with fail-safe defaulting.
 *
 * Never throws on user input: missing sections and unparseable values fall
 * back to `./defaults` and every assumption lands in `warnings` (section
 * defaults, corrected hex, unknown theme/margin/version, ignored lines —
 * value problems name their 1-based line number).
 *
 * Hex policy: `#` prefix and case are canonical spellings (normalized
 * silently); 3-char shorthand is expanded with a warning; anything else is
 * malformed (default applied + warning).
 */
import { createDefaultStyleGuide } from './defaults';
import { closestNames } from '../closest-names';
import { tableHeaderPairNote } from './guide-contrast';
import { HEADER_TOKENS } from '../ooxml/header-tokens';
import { resolvePageSize } from '../page/spec';
import { parseLength, splitLength } from '../page/length';
import {
  STYLE_GUIDE_CALLOUT_THEMES,
  STYLE_GUIDE_MARGINS,
  type StyleGuideCalloutTag,
  type StyleGuideCalloutTheme,
  type StyleGuideTitle,
  type StyleGuideConfig,
  type StyleGuideMargin,
  type StyleGuideParseResult,
} from './types';

/** Directory (repo-relative) where bundled guide markdown files live. */
export const BUNDLED_GUIDE_DIR = 'packages/engine/templates/guides';

/**
 * Named-guide path convention: `corporate` ->
 * `packages/engine/templates/guides/corporate.md`. Names are trimmed,
 * lowercased, and a trailing `.md` is accepted. Bundled files themselves
 * ship in a later slice; this helper pins the convention only.
 */
export function bundledGuidePath(name: string): string {
  const base = String(name ?? '').trim().toLowerCase().replace(/\.md$/, '');
  return `${BUNDLED_GUIDE_DIR}/${base}.md`;
}

/** True for file-backed refs (`./brand.md`, `/workspace/g.md`, `C:\g.md`); else a named guide. */
export function isFileGuideRef(ref: string): boolean {
  const v = String(ref ?? '').trim();
  return (
    v.toLowerCase().endsWith('.md') || v.includes('/') || v.includes('\\')
  );
}

/**
 * Normalize a user hex spelling to OOXML 6-char uppercase (no `#`).
 * Returns null when the value is malformed (caller defaults + warns).
 */
export function normalizeHexColor(raw: unknown): string | null {
  if (typeof raw !== 'string') return null;
  const v = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{6}$/.test(v)) return v;
  return null;
}

/** True only for exact 3-char shorthand (`#RGB`); caller expands + warns. */
export function isShorthandHex(raw: unknown): boolean {
  if (typeof raw !== 'string') return false;
  return /^[0-9A-Fa-f]{3}$/.test(raw.trim().replace(/^#/, ''));
}

export function expandShorthandHex(raw: string): string {
  const v = raw.trim().replace(/^#/, '').toUpperCase();
  return v.split('').map((c) => c + c).join('');
}

function parseBoolean(raw: string): boolean | null {
  const v = raw.trim().toLowerCase();
  if (v === 'true' || v === 'yes' || v === 'on' || v === '1') return true;
  if (v === 'false' || v === 'no' || v === 'off' || v === '0') return false;
  return null;
}

function normKey(raw: string): string {
  return raw.trim().toLowerCase().replace(/[\s\-_]+/g, '');
}

function stripBullet(line: string): string | null {
  const m = /^[\s]*[-*][\s]+(.*)$/.exec(line);
  return m ? m[1].trim() : null;
}

function splitKeyValue(text: string): { key: string; value: string } | null {
  const idx = text.indexOf(':');
  if (idx <= 0) return null;
  return {
    key: text.slice(0, idx).trim(),
    value: text.slice(idx + 1).trim(),
  };
}

const SECTION_ALIASES: Record<string, string> = {
  palette: 'palette',
  typography: 'typography',
  tables: 'tables',
  table: 'tables',
  callouts: 'callouts',
  callout: 'callouts',
  codeblocks: 'codeBlocks',
  codeblock: 'codeBlocks',
  code: 'codeBlocks',
  layout: 'layout',
  header: 'header',
  footer: 'footer',
  brand: 'brand',
  charts: 'charts',
  chart: 'charts',
};

const KNOWN_SECTIONS = [
  'palette',
  'tables',
  'typography',
  'callouts',
  'codeBlocks',
  'layout',
] as const;

function isCalloutTheme(v: string): v is StyleGuideCalloutTheme {
  return (STYLE_GUIDE_CALLOUT_THEMES as readonly string[]).includes(v);
}

/** The keys of each section as a person writes them, for the did-you-mean of an unknown key. */
const GUIDE_KEYS: Record<string, string[]> = {
  palette: ['Primary', 'Secondary', 'Accent', 'Neutral Dark', 'Neutral Light', 'Chart Palette', 'Link'],
  tables: ['Header Fill', 'Header Text', 'Header Bold', 'Alternating Fill', 'Border Color', 'Keep Together', 'Space After'],
  charts: ['Width', 'Height', '3D Width', '3D Height', 'Gridline Color', 'Font Family', 'Font Size', 'Title Size'],
  typography: ['Font Family', 'Heading Font', 'Code Font', 'Body Size', 'Line Spacing', 'Title', 'Heading 1', 'Heading 2', 'Heading 3'],
  callouts: ['Default Theme', 'Space After', 'Note Theme', 'Tip Theme', 'Important Theme', 'Warning Theme', 'Caution Theme'],
  codeBlocks: ['Background', 'Border Color'],
  layout: ['Margin', 'Page Size', 'Prevent Orphan Headings', 'Widow Control'],
  brand: ['Logo', 'Logo In Header'],
  header: ['Left', 'Center', 'Right'],
  footer: ['Left', 'Center', 'Right'],
};

/** The margin that a guide writes as a length, in twips, or null when it is not a length from 0.25 to 3 inches. */
export function marginLengthTwips(text: string): number | null {
  if (!splitLength(text)) return null;
  try {
    const twips = parseLength(text, 'margin');
    return twips >= 360 && twips <= 4320 ? twips : null;
  } catch {
    return null;
  }
}

function isMargin(v: string): v is StyleGuideMargin {
  return (STYLE_GUIDE_MARGINS as readonly string[]).includes(v);
}

/**
 * Reads a style guide written in Markdown and returns `{ config, warnings }`. It never throws: any text gives a valid result, and `warnings` list what it could not use.
 * A guide with a version that the engine does not know is read as version 1.
 */
export function parseStyleGuide(markdown: string): StyleGuideParseResult {
  const warnings: string[] = [];
  const config = createDefaultStyleGuide();
  try {
    if (typeof markdown !== 'string') {
      warnings.push('input is not text; full built-in defaults applied');
      return { config, warnings, defaultsUsed: [...KNOWN_SECTIONS] };
    }
    const seenSections = new Set<string>();
    const seenKeys = new Set<string>();
  const explicit = new Set<string>();
    let current: string | null = null;
    let titleSeen = false;
    const descriptionLines: string[] = [];

    const lines = markdown.split(/\r?\n/);
    let hasDescription = false;
    for (let i = 0; i < lines.length; i++) {
      const lineNo = i + 1;
      let line = lines[i];
      // Strip inline HTML comments; skip comment-only/empty lines.
      line = line.replace(/<!--.*?-->/g, '').trim();
      if (line === '') continue;
      if (/^<!--/.test(lines[i].trim())) continue;

      const h2 = /^##\s+(.*)$/.exec(line);
      if (h2) {
        const name = normKey(h2[1]);
        const mapped = SECTION_ALIASES[name];
        if (mapped) {
          current = mapped;
          seenSections.add(mapped);
        } else {
          warnings.push(
            `line ${lineNo}: unknown section '${h2[1].trim()}' ignored`,
          );
          current = null;
        }
        continue;
      }

      const h1 = /^#\s+(.*)$/.exec(line);
      if (h1 && !titleSeen) {
        titleSeen = true;
        const title = h1[1].trim().replace(/^style guide\s*:\s*/i, '');
        if (title !== '') config.name = title;
        else warnings.push(`line ${lineNo}: empty guide title; default name kept`);
        current = null;
        continue;
      }
      if (h1) {
        warnings.push(`line ${lineNo}: duplicate guide title '${h1[1].trim()}' ignored; kept '${config.name}'`);
        continue;
      }

      const bullet = stripBullet(line);
      if (bullet !== null) {
        const kv = splitKeyValue(bullet);
        if (kv === null) {
          warnings.push(`line ${lineNo}: unparseable bullet ignored ('${bullet}')`);
          continue;
        }
        const key = normKey(kv.key);
        if (key === 'version' && current === null) {
          const n = Number(kv.value);
          if (n === 1) {
            // known version — nothing to do
          } else {
            warnings.push(
              `line ${lineNo}: unknown guide version '${kv.value}'; parsing best-effort under v1 schema`,
            );
          }
          continue;
        }
        if (current === null) {
          warnings.push(`line ${lineNo}: bullet outside any section ignored ('${kv.key}')`);
          continue;
        }
        const dupKey = `${current}:${key}`;
        if (seenKeys.has(dupKey)) {
          warnings.push(
            `line ${lineNo}: duplicate key '${kv.key}' in '${current}' overwrites earlier value; kept '${kv.value}'`,
          );
        } else {
          seenKeys.add(dupKey);
        }
        applyKey(config, warnings, current, kv.key, kv.value, lineNo, explicit);
        continue;
      }

      // Bare `Version: N` line outside a section (non-bullet spelling).
      const bare = splitKeyValue(line);
      if (bare && normKey(bare.key) === 'version' && current === null) {
        if (Number(bare.value) !== 1) {
          warnings.push(
            `line ${lineNo}: unknown guide version '${bare.value}'; parsing best-effort under v1 schema`,
          );
        }
        continue;
      }

      if (current === null) {
        if (/^#{1,6}\s/.test(line)) {
          warnings.push(`line ${lineNo}: heading outside any section ignored ('${line}')`);
          continue;
        }
        descriptionLines.push(line);
        hasDescription = true;
        continue;
      }
      warnings.push(`line ${lineNo}: non-bullet line inside '${current}' ignored`);
    }

    if (hasDescription) config.description = descriptionLines.join('\n');
    else delete config.description;

    // A guide that leaves a section out is normal: the built-in defaults fill it, and `defaultsUsed` says which.
    config.explicit = [...explicit].sort();
    // The accent of the guide is also the table header, and the light neutral the banded rows, unless the guide names them.
    if (explicit.has('palette.primary') && !explicit.has('tables.headerfill')) config.tables.headerFill = config.palette.primary;
    if (explicit.has('palette.neutrallight') && !explicit.has('tables.alternatingfill') && config.palette.neutralLight) config.tables.alternatingFill = config.palette.neutralLight;
    const pair = tableHeaderPairNote(config);
    if (pair) warnings.push(pair);
    const defaultsUsed = KNOWN_SECTIONS.filter((s) => !seenSections.has(s));
    // A guide with no section at all is most likely not a guide (a wrong file, an empty file), so that one is worth a word.
    if (seenSections.size === 0) {
      warnings.push(`no guide section found (a guide has sections such as ${KNOWN_SECTIONS.slice(0, 3).map((s) => `'## ${s[0].toUpperCase()}${s.slice(1)}'`).join(', ')}); the built-in defaults apply to everything`);
    }
    return { config, warnings, defaultsUsed };
  } catch (err) {
    warnings.push(
      `parser recovered from internal error (${err instanceof Error ? err.message : String(err)}); defaults applied where unset`,
    );
    return { config, warnings, defaultsUsed: [] };
  }
}

/**
 * Reads a length from the guide. Sizes accept `in`, `cm`, `mm` and `pt` (stored as inches); text sizes accept `pt`
 * only (stored as points). A number with no unit uses the key's natural unit (inches for sizes, points for text
 * sizes). An unknown unit is never reinterpreted: the value is not used and the warning names the unit.
 */
function lengthField(
  warnings: string[],
  set: (v: number) => void,
  label: string,
  value: string,
  lineNo: number,
  kind: 'size' | 'text' | 'space',
): void {
  const m = /^\s*(-?\d+(?:\.\d+)?)\s*([A-Za-z"]*)\s*$/.exec(value);
  if (!m) {
    warnings.push(`line ${lineNo}: ${label} '${value.trim()}' is not a number with an optional unit; built-in default applies`);
    return;
  }
  const n = Number(m[1]);
  const unit = m[2].toLowerCase();
  const accepted = kind === 'size' ? 'in, cm, mm, pt' : 'pt';
  if (kind === 'space') {
    if (unit !== '' && unit !== 'pt') {
      warnings.push(`line ${lineNo}: ${label} unit '${m[2]}' is not supported (use pt); value not used, built-in default applies`);
      return;
    }
    if (!(n >= 0 && n <= 72)) {
      warnings.push(`line ${lineNo}: ${label} '${value.trim()}' is outside 0 to 72 pt; built-in default applies`);
      return;
    }
    set(n);
    return;
  }
  if (kind === 'size') {
    const inches = unit === '' || unit === 'in' || unit === '"' ? n : unit === 'cm' ? n / 2.54 : unit === 'mm' ? n / 25.4 : unit === 'pt' ? n / 72 : undefined;
    if (inches === undefined) {
      warnings.push(`line ${lineNo}: ${label} unit '${m[2]}' is not supported (use ${accepted}); value not used, built-in default applies`);
      return;
    }
    if (!(inches >= 0.1 && inches <= 22)) {
      warnings.push(`line ${lineNo}: ${label} '${value.trim()}' is outside 0.1 to 22 inches; built-in default applies`);
      return;
    }
    set(Math.round(inches * 10000) / 10000);
    return;
  }
  if (unit !== '' && unit !== 'pt') {
    warnings.push(`line ${lineNo}: ${label} unit '${m[2]}' is not supported (use ${accepted}); value not used, built-in default applies`);
    return;
  }
  if (!(n >= 4 && n <= 200)) {
    warnings.push(`line ${lineNo}: ${label} '${value.trim()}' is outside 4 to 200 pt; built-in default applies`);
    return;
  }
  set(n);
}

function hexField(
  config: StyleGuideConfig,
  warnings: string[],
  set: (v: string) => void,
  fallback: string,
  label: string,
  value: string,
  lineNo: number,
): void {
  const direct = normalizeHexColor(value);
  if (direct !== null) {
    set(direct);
    return;
  }
  if (isShorthandHex(value)) {
    const expanded = expandShorthandHex(value);
    set(expanded);
    warnings.push(
      `line ${lineNo}: ${label} shorthand '${value.trim()}' expanded to '${expanded}'`,
    );
    return;
  }
  set(fallback);
  warnings.push(
    `line ${lineNo}: ${label} has malformed hex '${value}'; default '${fallback}' applied`,
  );
}

function tagThemeField(
  config: StyleGuideConfig,
  warnings: string[],
  tag: StyleGuideCalloutTag,
  label: string,
  value: string,
  lineNo: number,
): void {
  const v = value.trim().toLowerCase();
  if (isCalloutTheme(v)) {
    (config.callouts.tagThemes ??= {})[tag] = v;
    return;
  }
  warnings.push(`line ${lineNo}: unknown callout theme '${value}' for ${label}; default theme applied`);
}

/** `11`, `11pt` or `11 pt` as a number, with the unit that the key allows, or null. */
function numberWithUnit(value: string, unit: string): number | null {
  const match = new RegExp(`^(\\d+(?:\\.\\d+)?)\\s*(?:${unit})?$`, 'i').exec(value.trim());
  return match ? Number(match[1]) : null;
}

/**
 * The comma-separated parts of a heading or title key: a colour, `bold` or `not bold`, a size such as `14pt` and, for the title, a font name.
 * Only what is named is set. Returns null, with a warning, when no part could be used.
 */
function textLook(warnings: string[], value: string, label: string, lineNo: number, takesFont: boolean): StyleGuideTitle | null {
  const look: StyleGuideTitle = {};
  const notes: string[] = [];
  for (const part of value.split(',').map((p) => p.trim()).filter((p) => p !== '')) {
    const size = /pt$/i.test(part) ? numberWithUnit(part, 'pt') : null;
    const color = normalizeHexColor(part) ?? (part.startsWith('#') && isShorthandHex(part) ? expandShorthandHex(part) : null);
    if (/^bold$/i.test(part)) look.bold = true;
    else if (/^(not\s+bold|normal|regular)$/i.test(part)) look.bold = false;
    else if (size !== null) {
      if (size >= 8 && size <= 96) look.sizePt = size;
      else notes.push(`line ${lineNo}: ${label} size '${part}' is not from 8 to 96 points; ignored`);
    } else if (color !== null) {
      if (look.color !== undefined) notes.push(`line ${lineNo}: ${label} has extra fragment '${part}' ignored`);
      else {
        look.color = color;
        if (part.replace('#', '').length === 3) notes.push(`line ${lineNo}: ${label} shorthand '${part}' expanded to '${color}'`);
      }
    } else if (takesFont && look.font === undefined && /^[\p{L}][\p{L}\p{N} _.-]*$/u.test(part)) look.font = part;
    else notes.push(`line ${lineNo}: ${label} has malformed hex '${part}'; fragment ignored`);
  }
  if (Object.keys(look).length === 0) {
    // Nothing could be used: one warning says so, and the parts need none of their own.
    warnings.push(`line ${lineNo}: ${label} has no colour or size that can be read ('${value}'); left unset`);
    return null;
  }
  warnings.push(...notes);
  return look;
}

function boolField(
  warnings: string[],
  set: (v: boolean) => void,
  fallback: boolean,
  label: string,
  value: string,
  lineNo: number,
): void {
  const parsed = parseBoolean(value);
  if (parsed !== null) {
    set(parsed);
    return;
  }
  set(fallback);
  warnings.push(
    `line ${lineNo}: ${label} has non-boolean '${value}'; default '${String(fallback)}' applied`,
  );
}

function applyKey(
  config: StyleGuideConfig,
  warnings: string[],
  section: string,
  rawKey: string,
  value: string,
  lineNo: number,
  explicit: Set<string>,
): void {
  const key = normKey(rawKey);
  const mark = `${section.toLowerCase()}.${key}`;
  explicit.add(mark);
  const unknown = (): void => {
    explicit.delete(mark);
    const near = closestNames(rawKey, GUIDE_KEYS[section] ?? []);
    const guess = near.length > 0 ? `; did you mean '${near[0]}'?` : '';
    warnings.push(`line ${lineNo}: unrecognized key '${rawKey}' in '${section}' ignored${guess}`);
  };

  switch (section) {
    case 'palette': {
      const d = createDefaultStyleGuide().palette;
      switch (key) {
        case 'primary':
          hexField(config, warnings, (v) => (config.palette.primary = v), d.primary, 'palette.primary', value, lineNo);
          return;
        case 'secondary':
          hexField(config, warnings, (v) => (config.palette.secondary = v), d.secondary as string, 'palette.secondary', value, lineNo);
          return;
        case 'accent':
          hexField(config, warnings, (v) => (config.palette.accent = v), d.accent as string, 'palette.accent', value, lineNo);
          return;
        case 'link': {
          const hex = normalizeHexColor(value);
          if (hex !== null) config.palette.link = hex;
          else warnings.push(`line ${lineNo}: palette.link '${value}' is not a colour written as #RRGGBB; links take Primary`);
          return;
        }
        case 'neutraldark':
          hexField(config, warnings, (v) => (config.palette.neutralDark = v), d.neutralDark as string, 'palette.neutralDark', value, lineNo);
          return;
        case 'neutrallight':
          hexField(config, warnings, (v) => (config.palette.neutralLight = v), d.neutralLight as string, 'palette.neutralLight', value, lineNo);
          return;
        case 'chartpalette': {
          const parts = value.split(',').map((p) => p.trim()).filter((p) => p !== '');
          const valid: string[] = [];
          const bad: string[] = [];
          for (const part of parts) {
            const direct = normalizeHexColor(part);
            if (direct !== null) {
              valid.push(direct);
              continue;
            }
            if (isShorthandHex(part)) {
              const expanded = expandShorthandHex(part);
              valid.push(expanded);
              warnings.push(
                `line ${lineNo}: chart palette shorthand '${part}' expanded to '${expanded}'`,
              );
              continue;
            }
            bad.push(part);
          }
          if (bad.length > 0) {
            warnings.push(
              `line ${lineNo}: chart palette entries malformed and dropped (${bad.map((b) => `'${b}'`).join(', ')})`,
            );
          }
          if (valid.length === 0) {
            config.palette.chartPalette = [...d.chartPalette];
            warnings.push(`line ${lineNo}: chart palette has no valid colors; default palette applied`);
          } else if (valid.length < 4) {
            const padded = [...valid];
            const present = new Set(valid.map((c) => c.toUpperCase()));
            for (const c of d.chartPalette) {
              if (padded.length >= 4) break;
              if (present.has(c.toUpperCase())) continue;
              padded.push(c);
              present.add(c.toUpperCase());
            }
            if (padded.length < 4) {
              warnings.push(
                `line ${lineNo}: chart palette fallback colors exhausted; duplicating defaults to reach 4 entries`,
              );
              let i = 0;
              while (padded.length < 4) {
                padded.push(d.chartPalette[i % d.chartPalette.length]);
                i += 1;
              }
            }
            config.palette.chartPalette = padded;
            warnings.push(
              `line ${lineNo}: chart palette has ${valid.length} valid colors (< 4); padded with defaults`,
            );
          } else {
            config.palette.chartPalette = valid;
          }
          return;
        }
        default:
          unknown();
          return;
      }
    }
    case 'tables': {
      const d = createDefaultStyleGuide().tables;
      switch (key) {
        case 'headerfill':
          hexField(config, warnings, (v) => (config.tables.headerFill = v), d.headerFill as string, 'tables.headerFill', value, lineNo);
          return;
        case 'headertext':
          hexField(config, warnings, (v) => (config.tables.headerText = v), d.headerText as string, 'tables.headerText', value, lineNo);
          return;
        case 'headerbold':
          boolField(warnings, (v) => (config.tables.headerBold = v), d.headerBold as boolean, 'tables.headerBold', value, lineNo);
          return;
        case 'alternatingfill':
          hexField(config, warnings, (v) => (config.tables.alternatingFill = v), d.alternatingFill as string, 'tables.alternatingFill', value, lineNo);
          return;
        case 'bordercolor':
          hexField(config, warnings, (v) => (config.tables.borderColor = v), d.borderColor as string, 'tables.borderColor', value, lineNo);
          return;
        case 'keeptogether':
          boolField(warnings, (v) => (config.tables.keepTogether = v), d.keepTogether as boolean, 'tables.keepTogether', value, lineNo);
          return;
        case 'spaceafter':
          lengthField(warnings, (v) => (config.tables.spaceAfterPt = v), 'tables.spaceAfter', value, lineNo, 'space');
          return;
        default:
          unknown();
          return;
      }
    }
    case 'charts': {
      config.charts ??= {};
      const charts = config.charts;
      switch (key) {
        case 'width':
          lengthField(warnings, (v) => (charts.widthIn = v), 'charts.width', value, lineNo, 'size');
          return;
        case 'height':
          lengthField(warnings, (v) => (charts.heightIn = v), 'charts.height', value, lineNo, 'size');
          return;
        case '3dwidth':
        case 'width3d':
          lengthField(warnings, (v) => (charts.width3dIn = v), 'charts.3dWidth', value, lineNo, 'size');
          return;
        case '3dheight':
        case 'height3d':
          lengthField(warnings, (v) => (charts.height3dIn = v), 'charts.3dHeight', value, lineNo, 'size');
          return;
        case 'gridlinecolor': {
          const hex = normalizeHexColor(value);
          if (hex !== null) charts.gridlineColor = hex;
          else if (isShorthandHex(value)) charts.gridlineColor = expandShorthandHex(value);
          else warnings.push(`line ${lineNo}: charts.gridlineColor '${value.trim()}' is not a hex colour; built-in default applies`);
          return;
        }
        case 'fontfamily':
          if (value.trim() === '') warnings.push(`line ${lineNo}: charts.fontFamily is empty; built-in default applies`);
          else charts.fontFamily = value.trim();
          return;
        case 'fontsize':
          lengthField(warnings, (v) => (charts.fontSizePt = v), 'charts.fontSize', value, lineNo, 'text');
          return;
        case 'titlesize':
          lengthField(warnings, (v) => (charts.titleSizePt = v), 'charts.titleSize', value, lineNo, 'text');
          return;
        default:
          unknown();
          return;
      }
    }
    case 'typography': {
      const d = createDefaultStyleGuide().typography;
      switch (key) {
        case 'fontfamily':
          if (value !== '') config.typography.fontFamily = value;
          else {
            config.typography.fontFamily = d.fontFamily;
            warnings.push(`line ${lineNo}: typography.fontFamily is empty; default kept`);
          }
          return;
        case 'headingfont':
          if (value !== '') config.typography.headingFont = value;
          else warnings.push(`line ${lineNo}: typography.headingFont is empty; the body font is used for headings`);
          return;
        case 'codefont':
          if (value !== '') config.typography.codeFont = value;
          else {
            config.typography.codeFont = d.codeFont;
            warnings.push(`line ${lineNo}: typography.codeFont is empty; default kept`);
          }
          return;
        case 'bodysize': {
          const size = numberWithUnit(value, 'pt');
          if (size !== null && size >= 7 && size <= 18) config.typography.bodySizePt = size;
          else warnings.push(`line ${lineNo}: Body Size '${value}' is not a size from 7 to 18 points (such as 11pt); the size of the template is kept`);
          return;
        }
        case 'linespacing': {
          const times = numberWithUnit(value, 'x');
          if (times !== null && times >= 1 && times <= 3) config.typography.lineSpacing = times;
          else warnings.push(`line ${lineNo}: Line Spacing '${value}' is not a multiple of single spacing from 1 to 3 (such as 1.15); the spacing of the template is kept`);
          return;
        }
        case 'title':
        case 'heading1':
        case 'heading2':
        case 'heading3': {
          const slot = key as 'title' | 'heading1' | 'heading2' | 'heading3';
          const look = textLook(warnings, value, `typography.${slot}`, lineNo, slot === 'title');
          if (look) config.typography[slot] = look;
          return;
        }
        default:
          unknown();
          return;
      }
    }
    case 'callouts': {
      const d = createDefaultStyleGuide().callouts;
      switch (key) {
        case 'defaulttheme': {
          const v = value.trim().toLowerCase();
          if (isCalloutTheme(v)) config.callouts.defaultTheme = v;
          else {
            config.callouts.defaultTheme = d.defaultTheme;
            warnings.push(`line ${lineNo}: unknown callout theme '${value}'; default '${d.defaultTheme}' applied`);
          }
          return;
        }
        case 'preferredthemes':
          // Removed: nothing ever read it. The Default Theme and the per-tag themes decide the callout colours.
          explicit.delete(mark);
          warnings.push(`line ${lineNo}: 'Preferred Themes' was removed from the guide format and is ignored; 'Default Theme' and the per-tag themes ('Note Theme', 'Tip Theme' and so on) decide the callout colours`);
          return;
        case 'spaceafter':
          lengthField(warnings, (v) => (config.callouts.spaceAfterPt = v), 'callouts.spaceAfter', value, lineNo, 'space');
          return;
        case 'notetheme':
          tagThemeField(config, warnings, 'note', 'Note Theme', value, lineNo);
          return;
        case 'tiptheme':
          tagThemeField(config, warnings, 'tip', 'Tip Theme', value, lineNo);
          return;
        case 'importanttheme':
          tagThemeField(config, warnings, 'important', 'Important Theme', value, lineNo);
          return;
        case 'warningtheme':
          tagThemeField(config, warnings, 'warning', 'Warning Theme', value, lineNo);
          return;
        case 'cautiontheme':
          tagThemeField(config, warnings, 'caution', 'Caution Theme', value, lineNo);
          return;
        default:
          unknown();
          return;
      }
    }
    case 'codeBlocks': {
      const d = createDefaultStyleGuide().codeBlocks;
      switch (key) {
        case 'background':
          hexField(config, warnings, (v) => (config.codeBlocks.background = v), d.background as string, 'codeBlocks.background', value, lineNo);
          return;
        case 'bordercolor':
          hexField(config, warnings, (v) => (config.codeBlocks.borderColor = v), d.borderColor as string, 'codeBlocks.borderColor', value, lineNo);
          return;
        default:
          unknown();
          return;
      }
    }
    case 'layout': {
      const d = createDefaultStyleGuide().layout;
      switch (key) {
        case 'margin': {
          const v = value.trim().toLowerCase();
          if (isMargin(v)) config.layout.margin = v;
          else {
            const twips = marginLengthTwips(value);
            if (twips !== null) config.layout.margin = value.trim();
            else {
              config.layout.margin = d.margin;
              warnings.push(`line ${lineNo}: margin '${value}' is not standard, narrow, wide or a length from 0.25 to 3 inches (such as 0.75in or 2cm); default '${d.margin}' applied`);
            }
          }
          return;
        }
        case 'pagesize':
          try {
            resolvePageSize(value.trim(), 'Page Size');
            config.layout.pageSize = value.trim();
          } catch {
            warnings.push(`line ${lineNo}: Page Size '${value}' is not a paper name (such as A4 or Letter) or a width and height; the paper of the template is kept`);
          }
          return;
        case 'preventorphanheadings':
          boolField(warnings, (v) => (config.layout.preventOrphanHeadings = v), d.preventOrphanHeadings as boolean, 'layout.preventOrphanHeadings', value, lineNo);
          return;
        case 'widowcontrol':
          boolField(warnings, (v) => (config.layout.widowControl = v), d.widowControl as boolean, 'layout.widowControl', value, lineNo);
          return;
        default:
          unknown();
          return;
      }
    }
    case 'brand': {
      switch (key) {
        case 'logo': {
          const file = value.trim();
          if (!/\.(png|jpe?g|gif|bmp|webp|tiff?|svg)$/i.test(file) || /(^|[\\/])\.\.([\\/]|$)|^[\\/]|^[A-Za-z]:/.test(file)) {
            explicit.delete(mark);
            warnings.push(`line ${lineNo}: Logo '${value}' is not the name of an image file (png, jpg, gif, webp, bmp, tiff or svg) in the folder of the guide; no logo is used`);
          } else (config.brand ??= {}).logo = file;
          return;
        }
        case 'logoinheader':
          boolField(warnings, (v) => ((config.brand ??= {}).logoInHeader = v), false, 'brand.logoInHeader', value, lineNo);
          return;
        default:
          unknown();
          return;
      }
    }
    case 'header':
    case 'footer': {
      const at = key === 'centre' ? 'center' : key;
      if (at !== 'left' && at !== 'center' && at !== 'right') {
        unknown();
        return;
      }
      for (const [token, word] of value.matchAll(/\{([^{}]*)\}/g)) {
        if (!(HEADER_TOKENS as readonly string[]).includes(word.toLowerCase())) warnings.push(`line ${lineNo}: ${token} is not a token, so it is written as text; the tokens are {title}, {page}, {pages} and {date}`);
      }
      if (value.trim() !== '') (config[section] ??= {})[at] = value.trim();
      return;
    }
    default:
      explicit.delete(mark);
      warnings.push(`line ${lineNo}: key '${rawKey}' in unknown section ignored`);
  }
}
