import type { Token } from 'marked';
import {
  ALLOWED_LINK_SCHEMES,
  AUTOLINK_PATTERN,
  CITATION_KEY_PATTERN,
  FOOTNOTE_REF_PATTERN,
  HTML_PATTERN,
  IMAGE_PATTERN,
  fail,
} from './constants';

export interface CitationDef {
  key: string;
  body: string;
  line: number;
}

export interface SpanSegment {
  text: string;
  bold: boolean;
  italic: boolean;
  code: boolean;
  strike?: boolean;
  linkUrl?: string;
  underline?: boolean;
  /** `<sub>` or `<sup>`. */
  vertAlign?: 'subscript' | 'superscript';
  /** `<br>`: a line break inside the paragraph; `text` is a line feed. */
  br?: true;
  /** Inline math: `text` is LaTeX source, built into an `m:oMath` by compose. */
  math?: true;
  /** Markdown line of a math segment, for error messages. */
  line?: number;
}

export interface FootnoteRefEntry {
  label: string;
  offset: number;
}

export interface ParsedInline {
  plainText: string;
  segments: SpanSegment[];
  footnoteRefs: string[];
  footnoteEntries?: FootnoteRefEntry[];
  citationKeys: string[];
}

/** The inline tags that Markdown text may hold: a line break, and what Markdown has no mark for. Every other tag is refused. */
export interface InlineTag {
  name: 'br' | 'sub' | 'sup' | 'u';
  closing: boolean;
}

const INLINE_TAG = /^<(?:(br)\s*\/?|(\/?)(sub|sup|u))>$/i;
const INLINE_TAGS = /<(?:br\s*\/?|\/?(?:sub|sup|u))>/gi;

export function inlineTag(raw: string): InlineTag | null {
  const found = INLINE_TAG.exec(raw.trim());
  if (!found) return null;
  return found[1] ? { name: 'br', closing: false } : { name: found[3].toLowerCase() as InlineTag['name'], closing: found[2] === '/' };
}

/** A web or mail address in angle brackets is a link, not a tag. */
export const ANGLE_LINK = /<(?:(?:https?:\/\/|mailto:)[^\s<>]*|[\w.+-]+@[\w-]+(?:\.[\w-]+)+)>/gi;

export function failOnImageOrHtml(source: string, line: number, what: string): void {
  // What stands between backticks is text, and so is a link's address written in angle brackets.
  const text = source.replace(/\\\\/g, '  ').replace(/(?<!\\)(`+)[\s\S]*?(?<!`)\1(?!`)/g, 'code').replace(/\]\(<[^<>\n]*>/g, '](link');
  if (IMAGE_PATTERN.test(text)) {
    fail(line, `images are out of scope in ${what}`, 'attach images with the image insert op instead');
  }
  const rest = text.replace(INLINE_TAGS, '').replace(ANGLE_LINK, 'link');
  if (HTML_PATTERN.test(rest) || AUTOLINK_PATTERN.test(rest)) {
    fail(line, `raw HTML is out of scope in ${what}`, 'use plain Markdown blocks instead of HTML tags');
  }
}

// The entities that marked leaves in text tokens, plus the named entities that are common in prose. Markdown allows any HTML entity;
// an entity that is not listed stays as typed.
const NAMED_ENTITIES: Record<string, string> = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: '\u00a0', copy: '\u00a9', reg: '\u00ae', trade: '\u2122', sect: '\u00a7',
  deg: '\u00b0', plusmn: '\u00b1', times: '\u00d7', divide: '\u00f7', middot: '\u00b7', bull: '\u2022', hellip: '\u2026',
  ndash: '\u2013', mdash: '\u2014', lsquo: '\u2018', rsquo: '\u2019', ldquo: '\u201c', rdquo: '\u201d', laquo: '\u00ab',
  raquo: '\u00bb', euro: '\u20ac', pound: '\u00a3', yen: '\u00a5', cent: '\u00a2',
};

/**
 * Text tokens from marked keep the characters as the author typed them, so an entity such as `&amp;` or `&#169;` is still in the
 * text. Run emission escapes the text again for XML, so the entities are decoded here, in one pass, as CommonMark reads them
 * (authored `&lt;` reads as `<`). A heading that fills a template's title slot is decoded with this function too, so that a title
 * reads the same in a template and in a blank document.
 */
export function unescapeMarkedText(text: string): string {
  return text.replace(/&(?:#(\d{1,7})|#[xX]([0-9a-fA-F]{1,6})|([A-Za-z][A-Za-z0-9]{1,31}));/g, (whole, dec?: string, hex?: string, name?: string) => {
    if (name !== undefined) return NAMED_ENTITIES[name] ?? whole;
    const code = dec !== undefined ? Number(dec) : parseInt(hex as string, 16);
    // CommonMark turns an invalid code point, NUL and a surrogate into U+FFFD.
    return code === 0 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff) ? '\ufffd' : String.fromCodePoint(code);
  });
}

export function plainJoin(text: string): string {
  return text.replace(/\r\n|\r|\n/g, ' ').replace(/[ \t]+/g, ' ').trim();
}

/**
 * Newlines inside one paragraph read as spaces. Span segments keep their raw
 * text through compile, so this runs both when segments are built and right
 * before `w:t` runs emit: run output never carries a raw line break.
 */
export function nlToSpace(text: string): string {
  return text.replace(/\r\n|\r|\n/g, ' ');
}

export interface RefStrip {
  text: string;
  refs: string[];
}

export function stripRefs(text: string): RefStrip {
  const refs: string[] = [];
  const found = text.match(FOOTNOTE_REF_PATTERN);
  if (found) {
    for (const marker of found) {
      refs.push(marker.slice(2, -1));
    }
  }
  const cleaned = text.replace(/\s*\[\^[^\]]+\]\s*/g, ' ').replace(/[ \t]+/g, ' ').trim();
  return { text: cleaned, refs };
}

export function validateLinkUrl(href: string, line: number): string {
  const trimmed = href.trim();
  if (trimmed.length === 0) {
    fail(line, 'link has an empty address', 'write [text](https://example.com) with a real address');
  }
  if (trimmed.includes('\n') || trimmed.includes('\r') || trimmed.includes('\0')) {
    fail(line, 'link address carries a line break', 'keep the address on one line');
  }
  let scheme = '';
  let hasScheme = false;
  const schemeMatch = /^([a-zA-Z][a-zA-Z0-9+.-]*):/.exec(trimmed);
  if (schemeMatch) {
    scheme = `${schemeMatch[1].toLowerCase()}:`;
    hasScheme = true;
  } else {
    try {
      const parsed = new URL(trimmed);
      scheme = parsed.protocol.toLowerCase();
      hasScheme = true;
    } catch {
      scheme = '';
      hasScheme = false;
    }
  }
  if (hasScheme && !ALLOWED_LINK_SCHEMES.has(scheme)) {
    fail(line, `link scheme '${scheme}' is not allowed`, 'use http, https, mailto, ftp, tel, sms, or a relative address');
  }
  if (trimmed.length > 2000) {
    fail(line, 'link address is too long', 'keep addresses under 2000 characters');
  }
  return trimmed;
}

export type InlineToken = Token & {
  raw: string;
  text?: string;
  href?: string;
  tokens?: InlineToken[];
};

export function parseInlineTokens(
  inlineTokens: readonly InlineToken[] | undefined,
  line: number,
  what: string,
  citationDefs: Map<string, CitationDef>,
  citationOrder: string[],
  citationNum: Map<string, number>,
  usedCitations: Set<string>
): ParsedInline {
  const segments: SpanSegment[] = [];
  const footnoteRefs: string[] = [];
  const citationKeys: string[] = [];
  const shadowPieces: Array<{ kind: 'text' | 'fn'; text?: string; label?: string }> = [];

  // The tags that are open where the walk is: they reach across the tokens between the opening and the closing tag.
  const open = new Set<'sub' | 'sup' | 'u'>();

  const pushSegment = (
    segText: string,
    flags: { bold: boolean; italic: boolean; strike?: boolean; code: boolean; linkUrl?: string }
  ): void => {
    const s: SpanSegment = {
      text: segText,
      bold: flags.bold,
      italic: flags.italic,
      code: flags.code,
    };
    if (flags.strike) s.strike = true;
    if (flags.linkUrl !== undefined) s.linkUrl = flags.linkUrl;
    if (open.has('u')) s.underline = true;
    if (open.has('sub')) s.vertAlign = 'subscript';
    if (open.has('sup')) s.vertAlign = 'superscript';
    segments.push(s);
  };

  const pushTextWithMarkers = (
    rawText: string,
    flags: { bold: boolean; italic: boolean; strike?: boolean; code: boolean; linkUrl?: string },
    isCodeLiteral: boolean
  ): void => {
    if (rawText.length === 0) return;
    if (isCodeLiteral) {
      const lit = nlToSpace(rawText);
      pushSegment(lit, { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: true, linkUrl: flags.linkUrl });
      shadowPieces.push({ kind: 'text', text: lit });
      return;
    }
    const cursor = 0;
    const combined = /(\[\^([^\]]+)\])|(\[@([^\]]+)\])/g;
    let match: RegExpExecArray | null;
    let cleaned = '';
    void cleaned;
    const first = true;
    const flush = (piece: string): void => {
      if (piece.length === 0) return;
      if (first) {
        cleaned += piece;
      } else {
        cleaned += piece;
      }
    };
    void flush;
    const pieces: Array<{ kind: 'text' | 'footnote' | 'citation'; text?: string; label?: string; key?: string }> = [];
    let lastIndex = 0;
    combined.lastIndex = 0;
    while ((match = combined.exec(rawText)) !== null) {
      if (match.index > lastIndex) {
        pieces.push({ kind: 'text', text: rawText.slice(lastIndex, match.index) });
      }
      if (match[1] !== undefined) {
        pieces.push({ kind: 'footnote', label: match[2] });
      } else if (match[3] !== undefined) {
        pieces.push({ kind: 'citation', key: match[4] });
      }
      lastIndex = match.index + match[0].length;
    }
    if (lastIndex < rawText.length) {
      pieces.push({ kind: 'text', text: rawText.slice(lastIndex) });
    }
    if (pieces.length === 0) return;
    let segText = '';
    const commitSeg = (): void => {
      if (segText.length > 0) {
        pushSegment(segText, { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl });
        segText = '';
      }
    };
    void commitSeg;
    for (const piece of pieces) {
      if (piece.kind === 'text') {
        segText += piece.text as string;
        shadowPieces.push({ kind: 'text', text: piece.text as string });
      } else if (piece.kind === 'footnote') {
        const label = piece.label as string;
        if (label.trim().length === 0) {
          fail(line, 'empty footnote marker', 'write [^label] with a label');
        }
        footnoteRefs.push(label);
        shadowPieces.push({ kind: 'fn', label });
        // Marker strips out; surrounding spaces stay as they are.
      } else if (piece.kind === 'citation') {
        const rawKey = (piece.key as string).trim();
        if (!CITATION_KEY_PATTERN.test(rawKey)) {
          fail(line, `citation key [@${piece.key}] is malformed`, 'use [@key] with letters, digits, :, _, - and one key per bracket');
        }
        if (!citationDefs.has(rawKey)) {
          fail(line, `undefined citation [@${rawKey}]`, 'add a matching [@key]: entry definition');
        }
        usedCitations.add(rawKey);
        if (!citationNum.has(rawKey)) {
          citationOrder.push(rawKey);
          citationNum.set(rawKey, citationOrder.length);
        }
        const num = citationNum.get(rawKey) as number;
        citationKeys.push(rawKey);
        const citeText = `[${num}]`;
        segText += citeText;
        shadowPieces.push({ kind: 'text', text: citeText });
      }
    }
    if (segText.length > 0) {
      pushSegment(nlToSpace(segText), { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl });
    }
    void cursor;
  };

  const walk = (
    tokens: readonly InlineToken[],
    flags: { bold: boolean; italic: boolean; strike?: boolean; linkUrl?: string }
  ): void => {
    for (const tok of tokens) {
      const t = tok as InlineToken & { title?: unknown };
      switch (t.type) {
        case 'text':
        case 'escape':
          pushTextWithMarkers(unescapeMarkedText(t.text ?? ''), { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl }, false);
          break;
        case 'strong':
          walk((t.tokens ?? []) as InlineToken[], { bold: true, italic: flags.italic, strike: flags.strike, linkUrl: flags.linkUrl });
          break;
        case 'em':
          walk((t.tokens ?? []) as InlineToken[], { bold: flags.bold, italic: true, strike: flags.strike, linkUrl: flags.linkUrl });
          break;
        case 'codespan':
          pushTextWithMarkers(unescapeMarkedText(t.text ?? ''), { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl }, true);
          break;
        case 'link': {
          const raw = t.raw ?? '';
          if (raw.startsWith('<') && !raw.match(ANGLE_LINK)) {
            fail(line, 'raw HTML is out of scope in ' + what, 'write links as [text](https://example.com) instead of <...>');
          }
          const footMatches = Array.from(raw.matchAll(/\[\^([^\]]+)\]/g));
          if (footMatches.length > 0 && footMatches.map((m) => m[0]).join('') === raw) {
            for (const fm of footMatches) {
              const label = fm[1];
              if (label.trim().length === 0) {
                fail(line, 'empty footnote marker', 'write [^label] with a label');
              }
              footnoteRefs.push(label);
              shadowPieces.push({ kind: 'fn', label });
            }
            break;
          }
          const citeLink = raw.match(/^\[@([^\]]+)\]$/);
          if (citeLink) {
            const rawKey = citeLink[1].trim();
            if (!CITATION_KEY_PATTERN.test(rawKey)) {
              fail(line, `citation key [@${citeLink[1]}] is malformed`, 'use [@key] with letters, digits, :, _, - and one key per bracket');
            }
            if (!citationDefs.has(rawKey)) {
              fail(line, `undefined citation [@${rawKey}]`, 'add a matching [@key]: entry definition');
            }
            usedCitations.add(rawKey);
            if (!citationNum.has(rawKey)) {
              citationOrder.push(rawKey);
              citationNum.set(rawKey, citationOrder.length);
            }
            const num = citationNum.get(rawKey) as number;
            citationKeys.push(rawKey);
            const citeText = `[${num}]`;
            pushSegment(citeText, { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl });
            shadowPieces.push({ kind: 'text', text: citeText });
            break;
          }
          const href = validateLinkUrl(String(t.href ?? ''), line);
          if (flags.linkUrl !== undefined) {
            fail(line, 'nested links are out of scope', 'keep one link per span without links inside links');
          }
          walk((t.tokens ?? []) as InlineToken[], { bold: flags.bold, italic: flags.italic, strike: flags.strike, linkUrl: href });
          break;
        }
        case 'parenMath':
        case 'dollarMath':
          if (flags.linkUrl !== undefined) {
            fail(line, 'inline math inside a link is out of scope', 'move the math outside the link text');
          }
          segments.push({ text: t.text ?? '', bold: false, italic: false, code: false, math: true, line });
          shadowPieces.push({ kind: 'text', text: `\\(${t.text ?? ''}\\)` });
          break;
        case 'image':
          fail(line, `images are out of scope in ${what}`, 'put images on their own block line instead of inside text');
          break;
        case 'html': {
          const tag = inlineTag(t.raw ?? '');
          if (!tag) fail(line, `raw HTML is out of scope in ${what}`, 'use Markdown; the only tags read are <br>, <sub>, <sup> and <u>');
          else if (tag.name === 'br') {
            segments.push({ text: '\n', bold: false, italic: false, code: false, br: true, ...(flags.linkUrl !== undefined ? { linkUrl: flags.linkUrl } : {}) });
            shadowPieces.push({ kind: 'text', text: ' ' });
          } else if (tag.closing) {
            if (!open.delete(tag.name)) fail(line, `</${tag.name}> closes nothing`, `write <${tag.name}> before the text and </${tag.name}> after it`);
          } else open.add(tag.name);
          break;
        }
        case 'br':
          // A hard break (two spaces or a backslash at the end of a line) is a line break, like <br>.
          segments.push({ text: '\n', bold: false, italic: false, code: false, br: true, ...(flags.linkUrl !== undefined ? { linkUrl: flags.linkUrl } : {}) });
          shadowPieces.push({ kind: 'text', text: ' ' });
          break;
        case 'del':
          walk((t.tokens ?? []) as InlineToken[], { bold: flags.bold, italic: flags.italic, strike: true, linkUrl: flags.linkUrl });
          break;
        case 'codespan2':
          pushSegment(t.raw ?? '', { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl });
          shadowPieces.push({ kind: 'text', text: t.raw ?? '' });
          break;
        default: {
          const maybeTokens = (t as { tokens?: InlineToken[] }).tokens;
          if (Array.isArray(maybeTokens) && maybeTokens.length > 0) {
            walk(maybeTokens, flags);
          } else if (typeof t.text === 'string' && t.text.length > 0) {
            pushTextWithMarkers(unescapeMarkedText(t.text), { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl }, false);
          } else if (typeof t.raw === 'string' && t.raw.length > 0) {
            pushSegment(t.raw, { bold: flags.bold, italic: flags.italic, strike: flags.strike, code: false, linkUrl: flags.linkUrl });
            shadowPieces.push({ kind: 'text', text: t.raw });
          }
          break;
        }
      }
    }
  };

  walk((inlineTokens ?? []) as InlineToken[], { bold: false, italic: false });
  for (const name of open) fail(line, `<${name}> is not closed`, `write </${name}> after the text`);

  const SENTINEL = '\uE000';
  let shadowStr = '';
  const fnOrder: string[] = [];
  for (const sp of shadowPieces) {
    if (sp.kind === 'text') {
      shadowStr += sp.text || '';
    } else if (sp.kind === 'fn') {
      shadowStr += SENTINEL;
      fnOrder.push(sp.label || '');
    }
  }

  const normalizedShadow = plainJoin(shadowStr);
  const footnoteEntries: FootnoteRefEntry[] = [];
  let sentinelIdx = 0;
  let offsetInClean = 0;
  for (let i = 0; i < normalizedShadow.length; i++) {
    if (normalizedShadow[i] === SENTINEL) {
      const label = fnOrder[sentinelIdx++];
      footnoteEntries.push({ label, offset: offsetInClean });
    } else {
      offsetInClean++;
    }
  }

  const plainText = plainJoin(segments.map((s) => (s.math ? `\\(${s.text}\\)` : s.text)).join(''));
  return { plainText, segments, footnoteRefs, footnoteEntries, citationKeys };
}

export function segmentsNeedSplit(segments: SpanSegment[]): boolean {
  if (segments.length === 0) return false;
  if (segments.some((s) => s.math || s.br || s.underline || s.vertAlign)) return true;
  if (segments.length > 1) {
    return segments.some((s) => s.bold || s.italic || s.strike || s.code || s.linkUrl !== undefined);
  }
  const only = segments[0];
  return only.bold || only.italic || only.strike || only.code || only.linkUrl !== undefined;
}
