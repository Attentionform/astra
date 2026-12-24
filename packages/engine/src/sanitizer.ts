import { asUtf8XmlPart } from './ooxml/part-text';
import { resolvePartName } from './ooxml/prune-unused-parts';
import { countHidden, removeHidden } from './sanitize-hidden';
import { removeLeftovers, stillHolds } from './sanitize-leftovers';
import { resolveRevisions, type UnresolvedRevision } from './ooxml/revisions';
import { commentThreadMap, commentThreadsCoveredBy, deleteCommentThread } from './ooxml/comments';
import type { DocxZipAdapter } from './parser/types';
import { z } from 'zod';
import AdmZip from './adm-zip-safe';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from './ooxml/dom-parser';
import { checkZipBombCeilings, clampZipEntryTimes } from './zip-hardening';
import { assertNoForbiddenMarkup, stripSvgActiveContent } from './ooxml/xxe-guard';
import { decodePartUri, decodeXmlEntities } from './ooxml/xml-entities';
import { PrefixRefusal, canonicaliseBufferMap } from './ooxml/prefix-canonicaliser';
import { assertOnlyReportedRevisions, OPAQUE_RE } from './sanitizer-postconditions';

export { assertNoForbiddenMarkup } from './ooxml/xxe-guard';

/**
 * Sprint-3 proofs: export-time metadata sanitizer.
 *
 * Purges revision/author/EXIF/PII traces from a DOCX package on export:
 * - RSIDs (`w:rsid*` attrs in document/styles/numbering/comments/… plus the
 *   `<w:rsid w:val>` element list in word/settings.xml)
 * - Authors (`w:author` / `w:initials` on tracked changes & comments,
 *   `dc:creator` / `cp:lastModifiedBy` in core props, `Company`/`Manager` in
 *   app props, `w:author` in people/personList parts)
 * - EXIF (JPEG APP1 Exif/XMP + APP13 Photoshop headers; PNG textual
 *   author/software/description chunks + eXIf + XMP)
 * - PII (email / phone / SSN / credit-card patterns): core/app/custom string
 *   properties plus body prose in document/headers/footers/footnotes/endnotes
 *   and the comment family (comments/commentsExtended/people), with split-run
 *   joining inside paragraphs so PII straddling adjacent w:t runs is caught;
 *   element text in customXml items, charts, and style-family parts (field
 *   codes such as w:instrText included via the element-text pass); carrier
 *   attributes in the comment family (e.g. people.xml w15:userId) and in
 *   style-family name attributes (w:name w:val); drawing alternative text
 *   (descr/title/name on wp:docPr and pic:cNvPr companions) in document-family
 *   parts; attribute values in chart and customXml parts (attribute scope adds
 *   a labeled-only bare-digit phone rule for tel/telephone/phone/mobile/fax
 *   labels, so "Phone: 5551234567" redacts while unlabeled years/counts and
 *   body w:t prose keep the conservative formatted-only phone scope).
 *   M2 extension (labeled/contextual ONLY, never global): body w:t prose and
 *   element text additionally redact labeled bare-digit phones
 *   (tel/telephone/phone/mobile/fax/call/contact + 7-15 digits, e.g.
 *   "call 5551234567") and labeled contiguous-9 SSN ("SSN 123456789").
 *   RESIDUAL (honest, by prior decision): UNLABELED bare-digit runs and
 *   UNLABELED contiguous-9 runs are NEVER redacted — global bare-digit
 *   matching is rejected (false positives on IDs/counts/years). "5551234567"
 *   alone and "123456789" alone survive; only the labeled shapes above
 *   redact.
 *
 * Zero-retention flag: `zeroRetention: true` (or env ASTRA_ZERO_RETENTION=1)
 * guarantees the report never echoes original author/PII values (counts only)
 * and no original bytes are retained in memory beyond the purge pass.
 *
 * Opt-in closure flags (both default false, compose with zeroRetention):
 * - `acceptAllRevisions: true` accepts tracked changes (Word "accept all"
 *   semantics): `w:del`/`w:moveFrom` subtrees removed entirely (deleted /
 *   moved-away text gone, incl. nested `w:ins`/`w:moveTo`); `w:ins`/`w:moveTo`
 *   unwrapped (inner runs kept, wrapper dropped);
 *   `w:moveFromRangeStart/End` + `w:moveToRangeStart/End` (+ customXml
 *   move/ins/del range markers) dropped; `w:cellIns`/`w:cellMerge` markers
 *   dropped (cell kept) while `w:cellDel` drops its containing `w:tc`
 *   (deleted cell gone); `*PrChange` family (`rPrChange/pPrChange/`
 *   `sectPrChange/numberingChange` + `tblPrChange/trPrChange/tcPrChange/`
 *   `tPrChange`, plus any other `W:*Change`) dropped keeping current
 *   formatting. Applies to document/headers/footers and every other word
 *   part via the shared document-XML pass. Malformed XML under this flag
 *   throws `E_VALIDATION` (fail-closed, never a silent clean report).
 * - `stripComments: true` removes `word/comments.xml` (+ `word/commentsExtended.xml`
 *   and `word/people.xml` only when `word/comments.xml` is present — standalone
 *   `people.xml` from external Word co-authoring without comments is preserved
 *   to avoid over-deletion; kept adjuncts still get author/RSID purging),
 *   plus orphan `word/_rels/<part>.rels` for each dropped part, purges all
 *   `w:commentRangeStart` / `w:commentRangeEnd` / `w:commentReference`
 *   elements from document/headers/footers, and drops the matching `Override`
 *   entries in `[Content_Types].xml` plus the comment `Relationship` entries
 *   in `word/_rels/document.xml.rels` so no dangling references survive
 *   (schema validation stays green). Malformed XML under this flag throws
 *   `E_VALIDATION` (fail-closed).
 * Deliberately preserved (benign, no secret): `w14:paraId` / `w15:paraId`
 * paragraph IDs (8-hex ST_LongHexNumber correlation IDs, no author/PII
 * payload) survive both flags.
 *
 * Macro/active-content gate (refuse-default): `vbaProject.bin` by name,
 * `word/activeX/*` by directory, `oleObject*.bin`/`activeX*.bin` bins
 * corroborated by a package relationship, plus `.rels` files containing a
 * macro relationship (`vbaProject`/`oleObject`/`activeX`/control rels) are
 * detected via `findMacroPartNames`. Default (neither `allowMacros` nor
 * `stripMacros`) throws `E_VALIDATION` naming the parts with a preserve-vs-
 * strip remedy and changes zero bytes; `allowMacros` preserves them
 * byte-identical; `stripMacros` removes bins + companions + macro-only rel
 * files and sweeps macro rel elements / content-type overrides (removals in
 * `strippedMacros`, detections in `macroParts`). Both flags together throw.
 */

export const SANITIZER_DEFAULT_AUTHOR = '';

/**
 * What the PII pass looks for, and what it does not, in words for a person to read. It follows the patterns
 * below (`EMAIL_RE`, `PHONE_RE`, the labeled phone and SSN rules, `SSN_RE`, `CREDIT_CARD_RE`); change both together.
 */
export const PII_COVERAGE: { readonly checked: readonly string[]; readonly notChecked: readonly string[] } = {
  checked: [
    'email addresses',
    'phone numbers (formatted, or digits after a label such as "phone", "tel", "mobile", "fax", "call" or "contact")',
    'US Social Security numbers (123-45-6789, or 9 digits after "SSN" or "Social Security")',
    'runs of 13 to 19 digits (card numbers)',
  ],
  notChecked: [
    'other national ID numbers (for example CPF and CNPJ)',
    'names',
    'postal addresses',
    'other digit runs without a label',
  ],
};

/** One sentence that states `PII_COVERAGE`, for a note beside the sanitize summary. */
export function piiCoverageSentence(): string {
  return `The PII check looks for ${PII_COVERAGE.checked.join('; ')}. It does not look for ${PII_COVERAGE.notChecked.join('; ')}.`;
}

export const SanitizeOptionsSchema = z
  .object({
    zeroRetention: z.boolean().optional(),
    purgeRSIDs: z.boolean().optional(),
    purgeAuthors: z.boolean().optional(),
    purgeExif: z.boolean().optional(),
    purgePII: z.boolean().optional(),
    /** Personal data in the text a reader sees. Follows `purgePII` when left out; the document properties and people list follow `purgePII` alone. */
    purgeBodyPII: z.boolean().optional(),
    acceptAllRevisions: z.boolean().optional(),
    stripComments: z.boolean().optional(),
    removeHiddenText: z.boolean().optional(),
    replacementAuthor: z.string().max(256).optional(),
    allowMacros: z.boolean().optional(),
    stripMacros: z.boolean().optional(),
  })
  .strict();

/**
 * What `scrubDocxBuffer` removes: `purgeAuthors`, `purgeRSIDs`, `purgeExif`, `purgePII`, `acceptAllRevisions`, `stripComments` and `stripMacros`. `zeroRetention` makes sure that the report never repeats a removed value and that no original bytes stay in memory after the purge. `allowMacros` keeps macros, and `replacementAuthor` is the name that authors become.
 */
export type SanitizeOptions = z.infer<typeof SanitizeOptionsSchema>;

/**
 * What `scrubDocxBuffer` did, as counts and part names, never as the removed values. Each field says what it counts.
 */
export interface SanitizeReport {
  ok: true;
  zeroRetention: boolean;
  removedRSIDs: number;
  purgedAuthors: number;
  strippedExifBytes: number;
  purgedPII: number;
  bodyPII: number;
  propsPII: number;
  /** How many tracked changes were accepted: deletions and moves away were removed, and insertions and moves in were kept. */
  acceptedRevisions: number;
  unresolvedRevisions?: UnresolvedRevision[];
  revisionByKind?: Record<string, number>;
  /** How many comment parts, comment references and comment entries in the package were removed. Counts only. */
  strippedComments: number;
  /** Pieces of hidden text, and hidden table rows, removed. */
  removedHiddenText: number;
  filesTouched: string[];
  /**
   * The parts that the sanitizer scanned for content, sorted by name: the document and its embedded parts, the document properties, the images (for metadata), and the package lists when the comment strip ran.
   * A purge count of zero next to a list here means that the parts were scanned and nothing was found.
   */
  scannedParts: string[];
  /** The number of parts in `scannedParts`. */
  scannedCount: number;
  /**
   * The names of package entries that were removed before sanitizing: entries with unsafe paths and entries of a program or script type, such as `.exe`, `.dll`, `.bat`, `.js` and `.lnk`.
   * The list has the names only, never the content. One such entry does not stop the export of an otherwise valid package. The length of the list is the number of entries removed.
   */
  droppedRogue: string[];
  /**
   * The macro and ActiveX parts that the input package holds, sorted by name, whether or not they were removed. It is in every report, and empty when there are none,
   * so that a decision to refuse, allow or strip them can be checked afterwards.
   */
  macroParts: string[];
  /**
   * The names of SVG images in `word/media` from which active content was removed: scripts, `foreignObject`, event handlers and links that run code. The list has the names only, never the content.
   * It is empty when no SVG needed this. An SVG that holds only shapes passes through unchanged.
   */
  strippedSvgActive: string[];
  /** The macro entries that `stripMacros` removed, sorted by name. It is empty unless the strip removed entries. Relationship files that only lost entries are listed in `filesTouched`. */
  strippedMacros: string[];
  /** What the document still holds that can tell about its author or source (hidden text, field results, embedded files), in words. */
  stillHolds: string[];
}

export function validateSanitizeOptionsStrict(op: unknown): {
  ok: true;
  options: Required<SanitizeOptions>;
} {
  const parsed = SanitizeOptionsSchema.safeParse(op ?? {});
  if (!parsed.success) {
    const detail = parsed.error.issues
      .map((i) => `${i.path.join('.') || '(root)'}: ${i.message} [${i.code}]`)
      .join('; ');
    throw new Error(
      `E_VALIDATION: invalid sanitizer options. ${detail}. ` +
        `Remedy: pass a strict subset of { zeroRetention, purgeRSIDs, purgeAuthors, purgeExif, purgePII, acceptAllRevisions, stripComments, removeHiddenText, replacementAuthor, allowMacros, stripMacros }.`
    );
  }
  const d = parsed.data;
  if (d.allowMacros === true && d.stripMacros === true) throw macroChoiceError();
  return {
    ok: true,
    options: {
      zeroRetention: d.zeroRetention ?? isZeroRetentionEnabled(),
      purgeRSIDs: d.purgeRSIDs ?? true,
      purgeAuthors: d.purgeAuthors ?? true,
      purgeExif: d.purgeExif ?? true,
      purgePII: d.purgePII ?? true,
      purgeBodyPII: d.purgeBodyPII ?? d.purgePII ?? true,
      acceptAllRevisions: d.acceptAllRevisions ?? false,
      stripComments: d.stripComments ?? false,
      removeHiddenText: d.removeHiddenText ?? false,
      replacementAuthor: d.replacementAuthor ?? SANITIZER_DEFAULT_AUTHOR,
      allowMacros: d.allowMacros ?? false,
      stripMacros: d.stripMacros ?? false,
    },
  };
}

/** Zero-retention mode: explicit option wins, otherwise env ASTRA_ZERO_RETENTION. */
export function isZeroRetentionEnabled(opts?: Pick<SanitizeOptions, 'zeroRetention'>): boolean {
  if (opts?.zeroRetention !== undefined) return opts.zeroRetention === true;
  const raw = (process.env.ASTRA_ZERO_RETENTION || '').trim().toLowerCase();
  return raw === '1' || raw === 'true' || raw === 'yes';
}

function resolveOptions(opts?: SanitizeOptions): Required<SanitizeOptions> {
  return validateSanitizeOptionsStrict(opts ?? {}).options;
}

// Matches any revision-save id attribute: w:rsidR, w:rsidRPr, w:rsidP,
// w:rsidRDefault, w:rsidTr, w:rsidTc, w:rsidSect, … (case-sensitive per OOXML).
// XML allows single quotes and white space around "=", so every attribute pattern below accepts both.
const RSID_ATTR_RE = /\s+w:rsid[A-Za-z]*\s*=\s*(?:"[^"]*"|'[^']*')/g;
// word/settings.xml carries the rsid history as elements, not attributes:
// <w:rsids><w:rsid w:val="00A1B2C3"/>…</w:rsids>. These carry no content value
// (document bytes are identical without them) and must be purged alongside
// the rsid* attributes above. Includes <w:rsidRoot w:val="…"/> (creation RSID).
const RSID_ELEM_RE = /<w:rsid(?:Root)?\s+w:val\s*=\s*(?:"[^"]*"|'[^']*')\s*\/>/g;
// After purging rsid elements the <w:rsids> wrapper is left empty — strip it
// cleanly so no empty revision container leaks structure.
const RSIDS_EMPTY_RE = /<w:rsids>\s*<\/w:rsids>/g;
const RSIDS_SELF_CLOSING_RE = /<w:rsids\s*\/>/g;
// Tracked-change / comment authorship. Covers w:author plus w15:author used by
// Word 2013+/365 in word/people.xml (<w15:person w15:author="…">).
// F3: capture the prefix so the replacement preserves w: vs w15: (hardcoding
// w:author leaves an undeclared w15: prefix use / drops the w15 binding).
const AUTHOR_ATTR_RE = /\s+(w|w15):author\s*=\s*(?:"[^"]*"|'[^']*')/g;
const INITIALS_ATTR_RE = /\s+w:initials\s*=\s*(?:"[^"]*"|'[^']*')/g;
const PRESENCE_INFO_TAG_RE = /<w15:presenceInfo\b(?:[^>"']|"[^"]*"|'[^']*')*>/g;
const PRESENCE_PROVIDER_NONE_RE = /\sw15:providerId\s*=\s*(["'])None\1/;
const PRESENCE_USERID_RE = /(\sw15:userId\s*=\s*)(?:"[^"]*"|'[^']*')/;

const EMAIL_RE = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g;
// Phone matcher (conservative scope, documented): covers leading-+ international,
// paren-grouped US, and bare US 555-123-4567 (dash/dot/space separated). It
// deliberately does NOT match plain 10-digit runs (e.g. 5551234567) or short
// fragments, to avoid mangling ordinary counts/IDs/years in document text.
// Statutory clause ids (DFARS/FAR/CFR/NIST 252.204-7012, including "clause"
// and section-sign forms) are NOT excluded here; they are filtered by
// isClauseCitedNumber at every phone site below. The filter fires only for
// clause-shaped runs (dot-then-dash, e.g. 252.204-7012), so real agency
// numbers after the same acronyms (NIST: 301-975-2000, DFARS: 703-697-7241)
// still redact. The leading-+ international and paren-grouped branches are
// never clause-shaped (clause ids never render parenthesized or with a `+`
// prefix), so they always redact — avoiding leaks near acronyms.
const PHONE_RE = /(\+\d[\d\s\-().]{6,}\d|\(\d{3}\)\s*\d{3}[\s\-.]\d{4}|\b\d{3}[\s\-.]\d{3}[\s\-.]\d{4}\b)/g;

// Clause-citation guard: acronyms whose nearby numbers may be statutory
// clause ids rather than phone numbers.
const CLAUSE_ACRONYM_RE = /\b(dfars|far|cfr|nist)\b/gi;
// Allowed gap between the acronym and the number: separators plus clause
// words, prior clause numbers (for "252.204-7012, 252.204-7013" lists),
// and list joints. Anything else (notably dash-only digit runs) breaks the
// guard so real phone numbers keep redacting.
const CLAUSE_GAP_RE =
  /^(?:[\s.:;§\-–—,()]*|\b(?:clause|clauses|section|sec\.?|no\.?|number|and)\b[\s.:;§\-–—,()]*|\b\d{2,3}\.\d{2,4}-\d{2,4}\b[\s.:;§\-–—,()]*)*$/i;
// Clause ids join groups with a dot then a dash (252.204-7012, 52.204-21);
// phone-shaped runs (dashes/dots throughout, no dot-dash pair) never match.
const CLAUSE_NUMBER_RE = /\b\d{2,3}\.\d{2,4}-\d{2,4}\b/;

/** True when the digit run at [start, end) is a statutory clause citation. */
function isClauseCitedNumber(text: string, start: number, end: number): boolean {
  if (!CLAUSE_NUMBER_RE.test(text.slice(start, end))) return false;
  const before = text.slice(Math.max(0, start - 64), start);
  CLAUSE_ACRONYM_RE.lastIndex = 0;
  let lastEnd = -1;
  let m: RegExpExecArray | null;
  while ((m = CLAUSE_ACRONYM_RE.exec(before)) !== null) {
    lastEnd = m.index + m[0].length;
  }
  CLAUSE_ACRONYM_RE.lastIndex = 0;
  if (lastEnd < 0) return false;
  return CLAUSE_GAP_RE.test(before.slice(lastEnd));
}

/** Phone redaction with the clause-citation guard applied. Counts only redacted runs. */
function redactPhonesWithClauseGuard(text: string, redact: boolean): { text: string; count: number } {
  const rx = new RegExp(PHONE_RE.source, 'g');
  const hits: Array<{ s: number; e: number }> = [];
  let m: RegExpExecArray | null;
  while ((m = rx.exec(text)) !== null) {
    if (m[0].length === 0) {
      rx.lastIndex++;
      continue;
    }
    const s = m.index;
    const e = m.index + m[0].length;
    if (!isClauseCitedNumber(text, s, e)) hits.push({ s, e });
  }
  if (!redact) return { text, count: hits.length };
  if (hits.length === 0) return { text, count: 0 };
  let out = '';
  let pos = 0;
  for (const h of hits) {
    out += text.slice(pos, h.s) + '[redacted]';
    pos = h.e;
  }
  out += text.slice(pos);
  return { text: out, count: hits.length };
}

// Labeled-only bare-digit phones (attribute carriers + body prose, never
// global): contiguous 7-15 digit runs redacted only when directly introduced
// by a tel/telephone/phone/mobile/fax/call/contact label in the same value
// (e.g. "Phone: 5551234567", "fax 5551234", "call 5551234567"). Bare-digit
// runs without such a label are never matched here, so years (2026), counts,
// and structural ids stay intact. Disjoint from PHONE_RE (which requires
// separators, parens, or a leading +), so no double-count when both passes
// run. Global bare-digit matching is REJECTED by prior decision (false
// positives on IDs/counts) — this labeled/contextual rule is the entire
// bare-digit scope; unlabeled digit runs are a documented residual.
const LABELED_PHONE_RE = /(\b(?:tel|telephone|phone|mobile|fax)\b\s*[:：]?\s*\+?)(\d{7,15})\b/gi;

// Body-prose labeled bare-digit phones: same rule as attributes plus
// call/contact conversational labels ("call 5551234567"). Years (2026) and
// short counts never match (7-15 digits required + label prefix).
const LABELED_BARE_PHONE_BODY_RE =
  /(\b(?:tel|telephone|phone|mobile|fax|call|contact)\b\s*[:#：]?\s*\+?)(\d{7,15})\b/gi;

// Body-prose labeled contiguous-9 SSN: "SSN 123456789" / "Social Security
// 123456789". Dashed 123-45-6789 is already covered globally by SSN_RE, so
// this matches contiguous-9 ONLY (no double-count on dashed). Unlabeled
// 9-digit runs are a documented residual (global matching rejected: IDs).
const LABELED_SSN_BODY_RE =
  /(\b(?:ssn|social\s*security)(?:\s*(?:number|no\.?))?\s*[:#：]?\s*)(\d{9})\b/gi;

/** Labeled bare-digit redaction (attribute values only). Keeps the label, redacts the digits. */
function redactLabeledPhones(text: string, redact: boolean): { text: string; count: number } {
  const rx = new RegExp(LABELED_PHONE_RE.source, 'gi');
  let count = 0;
  const out = text.replace(rx, (_m: string, prefix: string, digits: string) => {
    void digits;
    count++;
    return redact ? `${prefix}[redacted]` : _m;
  });
  // Counting pass must report hits even when redact is false (replace ran
  // with identity above, so count is exact either way).
  if (!redact) return { text, count };
  return { text: out, count };
}

/**
 * M2 body-prose labeled bare-digit redaction (w:t prose + element text,
 * never global): labeled bare phones ("call 5551234567") + labeled
 * contiguous-9 SSN ("SSN 123456789"). Keeps the label, redacts the digits.
 * Unlabeled years/counts/IDs never match (label prefix required).
 */
function redactLabeledBareBody(text: string, redact: boolean): { text: string; count: number } {
  let count = 0;
  let out = text;
  const phoneRx = new RegExp(LABELED_BARE_PHONE_BODY_RE.source, 'gi');
  out = out.replace(phoneRx, (_m: string, prefix: string, digits: string) => {
    void digits;
    count++;
    return redact ? `${prefix}[redacted]` : _m;
  });
  const ssnRx = new RegExp(LABELED_SSN_BODY_RE.source, 'gi');
  out = out.replace(ssnRx, (_m: string, prefix: string, digits: string) => {
    void digits;
    count++;
    return redact ? `${prefix}[redacted]` : _m;
  });
  if (!redact) return { text, count };
  return { text: out, count };
}

/** Digit-only spans of labeled bare-digit hits in `joined` (prefix excluded, digits only). */
function labeledBareDigitSpans(joined: string): Array<{ s: number; e: number }> {
  const spans: Array<{ s: number; e: number }> = [];
  for (const src of [LABELED_BARE_PHONE_BODY_RE.source, LABELED_SSN_BODY_RE.source]) {
    const rx = new RegExp(src, 'gi');
    let m: RegExpExecArray | null;
    while ((m = rx.exec(joined)) !== null) {
      const prefix = m[1] ?? '';
      const digits = m[2] ?? '';
      if (!digits) continue;
      const ds = m.index + prefix.length;
      spans.push({ s: ds, e: ds + digits.length });
      if (m[0].length === 0) rx.lastIndex++;
    }
  }
  return spans.sort((a, b) => a.s - b.s);
}
// SSN (US): 123-45-6789. Distinct length (9 digits, 3-2-4) — no overlap with
// PHONE (10 digits) or CREDIT_CARD (13-19 digits).
const SSN_RE = /\b\d{3}-\d{2}-\d{4}\b/g;
// Credit card: 13-19 digits, contiguous or spaced/dashed grouped
// (e.g. 4111111111111111, 4111 1111 1111 1111, 4111-1111-1111-1111).
// Starts/ends on a digit; single space/dash allowed between digits.
// Deliberately redacts any 13-19 digit run (Luhn-lite alternative: over-redact
// rather than leak PII on non-Luhn test numbers).
const CREDIT_CARD_RE = /\b\d(?:[ -]?\d){12,18}\b/g;

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** Central XXE / DTD detector lives in ooxml/xxe-guard (single pattern for all ingress points). */

/** P0-6: Reject / strip rogue zip entries containing parent traversal segments, absolute paths, drive letters, or control chars */
export function isRogueZipEntry(entryName: string): boolean {
  const trimmed = entryName.trim();
  const normalized = trimmed.replace(/\\/g, '/');
  // '..' blocks only as a full path segment (a/../b, ../x) so legit dotted
  // filenames (my..photo.png, report...final.docx) survive while traversal dies.
  const hasParentSegment = normalized.split('/').some((seg) => seg === '..');
  if (
    trimmed.startsWith('/') ||
    trimmed.startsWith('\\') ||
    /^[a-zA-Z]:/.test(trimmed) ||
    hasParentSegment ||
    // eslint-disable-next-line no-control-regex -- intentional: rogue-entry gate must detect C0 controls + DEL in zip entry names
    /[\x00-\x1f\x7f]/.test(entryName)
  ) {
    return true;
  }
  return false;
}

function isXmlPart(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith('.xml') || lower.endsWith('.rels') || lower === '[content_types].xml';
}

/**
 * Executable / active entries never belong in a docx payload (macros live in
 * vbaProject.bin, not in loose exe/js parts). Deny-list on the final segment
 * after the last / (backslash-tolerant), case-insensitive, so
 * evil/malware.exe, evil/TOOL.BAT, and nested drops all match while
 * word/media/image.exe.png (final ext png) passes. Choice (documented):
 * same silent drop+count path as rogue entries, not a loud throw — a loud
 * throw would break export of legit packages that merely carry an opaque
 * third-party part, and the report list keeps the drop visible. The list is
 * intentionally narrow (known execution vectors); completeness is a known
 * gap, see report.
 */
const BLOCKED_EXECUTABLE_EXTS = new Set([
  'exe',
  'dll',
  'bat',
  'cmd',
  'ps1',
  'psm1',
  'vbs',
  'js',
  'jse',
  'ws',
  'wsf',
  'scr',
  'msi',
  'lnk',
  'jar',
  'hta',
  'cpl',
  'com',
  'pif',
  'reg',
  'url',
]);

export function isBlockedExecutableEntry(entryName: string): boolean {
  const afterSlash = entryName.split('/').pop() ?? '';
  const segment = afterSlash.split('\\').pop() ?? '';
  const dot = segment.lastIndexOf('.');
  if (dot < 0) return false;
  return BLOCKED_EXECUTABLE_EXTS.has(segment.slice(dot + 1).toLowerCase());
}

/** Single drop predicate: rogue path shapes plus denied executables. */
function isDroppedEntry(entryName: string): boolean {
  return isRogueZipEntry(entryName) || isBlockedExecutableEntry(entryName);
}

/**
 * Macro/active-content gate (refuse-default).
 *
 * Detection rule (documented, conservative so legit embeddings survive):
 * - `vbaProject.bin` (exact basename, case-insensitive) is macro by NAME
 *   alone — a VBA project part is never legit document content.
 * - Everything under `word/activeX/` (bins, control XMLs, their rels) is
 *   macro by DIRECTORY alone — that cluster only exists for ActiveX controls.
 * - `oleObject*.bin` / `activeX*.bin` bins outside `word/embeddings/` and
 *   outside the shapes below count only when CORROBORATED by a package
 *   relationship targeting them (an unreferenced `word/oleObject1.bin` stays
 *   a legit opaque part, matching the long-standing R-10 passthrough).
 *   EXCEPTION (M4): `word/embeddings/*.xlsm|*.xlsb|*.bin` are macro by NAME
 *   alone (no corroboration) — opaque binaries the content scans cannot see
 *   (only *.xlsx + *.xml are scanned). Same refuse-default disposition as
 *   vbaProject. Legit *.xlsx workbooks are unaffected.
 * - A `.rels` file counts when it contains a macro relationship: a
 *   `Type` naming `vbaProject` / `oleObject` / `activeX` (or the ActiveX
 *   control rel type), or a `Target` naming a macro bin above.
 *
 * Disposition: default (neither flag) REFUSES with `E_VALIDATION` naming the
 * parts; `allowMacros` preserves bytes verbatim; `stripMacros` removes macro
 * bins + same-stem companion XMLs + macro-only rel files and sweeps macro
 * Relationship elements / content-type overrides from kept files. Both flags
 * together are a usage error (refuse, choose one).
 */

/** Final path segment of a zip entry name (backslash-tolerant). */
function macroBasename(entryName: string): string {
  const afterSlash = entryName.split('/').pop() ?? '';
  return afterSlash.split('\\').pop() ?? '';
}

/** Exact `vbaProject.bin` basename (case-insensitive). */
function isVbaProjectBinName(basename: string): boolean {
  return basename.toLowerCase() === 'vbaproject.bin';
}

/** Whole `word/activeX/` cluster (bins, control XMLs, their rels). */
function isActiveXPartName(entryName: string): boolean {
  return /^word\/activex\//i.test(entryName);
}

/** `oleObject*.bin` / `activeX*.bin` basename shape (needs rel corroboration). */
function isCorroboratedMacroBinName(basename: string): boolean {
  const lower = basename.toLowerCase();
  return lower.endsWith('.bin') && (lower.startsWith('oleobject') || lower.startsWith('activex'));
}

/**
 * M4 opaque embedding binaries: `word/embeddings/*.xlsm|*.xlsb|*.bin` are
 * macro by NAME alone (no relationship corroboration required). Rationale:
 * these are opaque binary blobs the sanitizer cannot scan (only *.xlsx +
 * *.xml get content scans) — macro-capable spreadsheet binaries (xlsm/xlsb)
 * and unidentified .bin payloads must not pass opaque by default. Same
 * refuse-default disposition as vbaProject (E_VALIDATION naming the parts;
 * --allow-macros preserves byte-identical, --strip-macros removes). Legit
 * `*.xlsx` workbooks are NOT in this set and keep flowing (scanned, intact).
 */
function isOpaqueEmbeddingMacroName(entryName: string): boolean {
  const lower = entryName.toLowerCase();
  if (!lower.startsWith('word/embeddings/')) return false;
  return lower.endsWith('.xlsm') || lower.endsWith('.xlsb') || lower.endsWith('.bin');
}

/** ActiveX control relationship type (points at the control XML companion). */
const ACTIVEX_CONTROL_REL_TYPE = 'http://schemas.microsoft.com/office/2006/relationships/control';

/** True for macro relationship Types (case-insensitive token match). */
function isMacroRelType(type: string): boolean {
  const lower = (type || '').toLowerCase();
  return (
    lower.includes('vbaproject') ||
    lower.includes('oleobject') ||
    lower.includes('activex') ||
    lower === ACTIVEX_CONTROL_REL_TYPE
  );
}

interface ParsedMacroRel {
  id: string;
  type: string;
  target: string;
  targetBase: string;
}

const MACRO_REL_TAG_RE = /<(?:[\w.-]+:)?Relationship\b[^>]*>/g;

/** One attribute of a relationship tag, either quote style, with XML character references decoded. */
function relAttribute(tag: string, name: string): string {
  const m = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return m ? decodeXmlEntities(m[1] ?? m[2] ?? '') : '';
}

function parseMacroRels(text: string): ParsedMacroRel[] {
  const out: ParsedMacroRel[] = [];
  if (!text.includes('Relationship')) return out;
  const re = new RegExp(MACRO_REL_TAG_RE.source, 'g');
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const tag = m[0];
    const target = decodePartUri(relAttribute(tag, 'Target'));
    out.push({
      id: relAttribute(tag, 'Id'),
      type: relAttribute(tag, 'Type'),
      target,
      targetBase: macroBasename(target),
    });
  }
  return out;
}

interface MacroEvidence {
  /** Macro parts (bins + cluster files + rels files containing a macro rel). */
  parts: string[];
  /** Parsed relationships per rels file (only files that were readable). */
  relsByFile: Map<string, ParsedMacroRel[]>;
}

/** Collects macro evidence over entry names (regex-only, never throws). */
function collectMacroEvidence(
  entryNames: Iterable<string>,
  readText?: (name: string) => string | null
): MacroEvidence {
  const names = [...entryNames];
  const relsByFile = new Map<string, ParsedMacroRel[]>();
  if (readText) {
    for (const n of names) {
      if (!n.toLowerCase().endsWith('.rels')) continue;
      let text: string | null = null;
      try {
        text = readText(n);
      } catch {
        text = null;
      }
      if (!text) continue;
      relsByFile.set(n, parseMacroRels(text));
    }
  }
  const referencedBases = new Set<string>();
  for (const rels of relsByFile.values()) {
    for (const r of rels) {
      if (r.targetBase) referencedBases.add(r.targetBase);
    }
  }
  const macroBins = new Set<string>();
  for (const n of names) {
    const base = macroBasename(n);
    if (isVbaProjectBinName(base) || isActiveXPartName(n)) {
      macroBins.add(n);
    } else if (isOpaqueEmbeddingMacroName(n)) {
      macroBins.add(n);
    } else if (isCorroboratedMacroBinName(base) && referencedBases.has(base)) {
      macroBins.add(n);
    }
  }
  const macroBinBases = new Set<string>();
  for (const n of macroBins) macroBinBases.add(macroBasename(n));
  const parts = new Set<string>(macroBins);
  for (const [file, rels] of relsByFile) {
    for (const r of rels) {
      if ((r.type && isMacroRelType(r.type)) || (r.targetBase && macroBinBases.has(r.targetBase))) {
        parts.add(file);
        break;
      }
    }
  }
  return { parts: [...parts].sort(), relsByFile };
}

/**
 * Lists macro/active-content part names (sorted): macro bins + ActiveX
 * cluster files + `.rels` files containing a macro relationship. [] when
 * the package carries no active content. Never throws (unreadable rels
 * simply contribute no corroboration).
 */
export function findMacroPartNames(
  entryNames: Iterable<string>,
  readText?: (name: string) => string | null
): string[] {
  return collectMacroEvidence(entryNames, readText).parts;
}

/** Refuse-default error: names the parts, offers preserve vs strip. */
export function macroRefusalError(parts: readonly string[], verb = 'process'): Error {
  const names = [...parts].sort();
  const shown = names.slice(0, 10).join(', ') + (names.length > 10 ? `, +${names.length - 10} more` : '');
  const remedy =
    'Pass --allow-macros to preserve macro parts and continue, or --strip-macros to remove macro parts and continue (never both).';
  const err = new Error(
    `E_VALIDATION: refusing to ${verb} document with macro/active content parts (${shown}). Remedy: ${remedy}`
  );
  (err as unknown as { code?: string }).code = 'E_VALIDATION';
  (err as unknown as { remedy?: string }).remedy = remedy;
  return err;
}

/** Both-flags usage error (preserve vs strip is an exclusive choice). */
export function macroChoiceError(): Error {
  const remedy = 'Pass exactly one of --allow-macros (preserve macro parts) or --strip-macros (remove macro parts).';
  const err = new Error(`E_VALIDATION: --allow-macros and --strip-macros are mutually exclusive. Remedy: ${remedy}`);
  (err as unknown as { code?: string }).code = 'E_VALIDATION';
  (err as unknown as { remedy?: string }).remedy = remedy;
  return err;
}

/**
 * A store of package entries that the macro strip works on. It has the four calls that the strip needs, so that it can run on a Map and on a live zip.
 */
export interface MacroEntryStore {
  names(): string[];
  readText(name: string): string | null;
  remove(name: string): void;
  writeText(name: string, text: string): void;
}

/** Adapts an in-memory package map to the strip seam. */
export function mapMacroStore(files: Map<string, Buffer>): MacroEntryStore {
  return {
    names: () => [...files.keys()],
    readText: (name: string) => {
      const buf = files.get(name);
      return buf ? buf.toString('utf8') : null;
    },
    remove: (name: string) => {
      files.delete(name);
    },
    writeText: (name: string, text: string) => {
      files.set(name, Buffer.from(text, 'utf8'));
    },
  };
}

/**
 * Removes macro Relationship elements targeting stripped parts (or carrying
 * a macro rel type) from a kept `.rels` part. Mirrors the comment-rel sweep;
 * malformed XML throws `E_VALIDATION` (fail-closed).
 */
function stripMacroRelationshipElements(
  xml: string,
  removedBasenames: Set<string>,
  context = 'rels part'
): { xml: string; removed: number; ids: string[] } {
  assertNoForbiddenMarkup(xml, context);
  const none = { xml, removed: 0, ids: [] as string[] };
  if (!xml.includes('Relationship')) return none;
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, context);
  const list = doc.getElementsByTagNameNS(REL_NS, 'Relationship');
  const doomed: Element[] = [];
  for (let i = 0; i < list.length; i++) {
    const el = list.item(i) as Element;
    const type = el.getAttribute('Type') ?? '';
    const target = el.getAttribute('Target') ?? '';
    const base = macroBasename(target);
    if ((type && isMacroRelType(type)) || (base && removedBasenames.has(base))) doomed.push(el);
  }
  if (doomed.length === 0) return none;
  const ids = doomed.map((el) => el.getAttribute('Id') ?? '').filter((id) => id !== '');
  for (const el of doomed) el.parentNode?.removeChild(el);
  return { xml: serializeWithProlog(head, doc), removed: doomed.length, ids };
}

const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const OFFICE_NS = 'urn:schemas-microsoft-com:office:office';

/** The part a `.rels` entry belongs to (`word/_rels/document.xml.rels` gives `word/document.xml`); null for the package root. */
function relsOwnerPart(relsName: string): string | null {
  const m = /^(.*\/)?_rels\/([^/]+)\.rels$/i.exec(relsName);
  return m ? `${m[1] ?? ''}${m[2]}` : null;
}

/** Refusal for a reference to a removed relationship that no known carrier rule covers. */
function macroReferenceError(part: string, detail: string): Error {
  const remedy =
    'Pass --allow-macros to keep the macro parts, or remove the element that points at the macro part in Word and retry.';
  const err = new Error(
    `E_VALIDATION: refusing to strip macro parts: ${part} still refers to a removed relationship (${detail}). Remedy: ${remedy}`
  );
  (err as unknown as { code?: string }).code = 'E_VALIDATION';
  (err as unknown as { remedy?: string }).remedy = remedy;
  return err;
}

/**
 * Checks that an element which a strip is about to delete as the carrier of a
 * removed relationship: `w:control` (ActiveX control), `c:externalData` (chart
 * data link) or `o:OLEObject` (embedded object; the preview picture around it
 * stays). Anything else is refused, never guessed.
 */
function strippedReferenceCarrier(el: Element, attr: Attr, part: string): Element {
  if (el.namespaceURI === W_NS && el.localName === 'control') return el;
  if (el.namespaceURI === CHART_NS && el.localName === 'externalData') return el;
  if (el.namespaceURI === OFFICE_NS && el.localName === 'OLEObject') return el;
  throw macroReferenceError(part, `${el.nodeName} ${attr.name}="${attr.value}"`);
}

/** True when the subtree holds a text run (`w:t`, `a:t`, `m:t`) with text in it. */
function holdsRunText(root: Element): boolean {
  const stack: Node[] = [root];
  while (stack.length > 0) {
    const node = stack.pop() as Node;
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.localName === 't' && (el.textContent ?? '').trim() !== '') return true;
    for (let c = el.firstChild; c; c = c.nextSibling) stack.push(c);
  }
  return false;
}

/**
 * Removes the elements of a kept part that still point at relationships the
 * strip deleted, so no dangling reference survives. Each removal is limited to
 * a known carrier that holds no text run; a `w:pict` or `w:object` left empty
 * is dropped; anything else is refused.
 */
function stripDanglingMacroReferences(
  xml: string,
  ids: ReadonlySet<string>,
  part: string
): { xml: string; removed: number } {
  const none = { xml, removed: 0 };
  let mentioned = false;
  for (const id of ids) {
    if (xml.includes(`"${id}"`) || xml.includes(`'${id}'`)) {
      mentioned = true;
      break;
    }
  }
  if (!mentioned) return none;
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, part);
  const doomed = new Set<Element>();
  const stack: Node[] = [doc.documentElement];
  while (stack.length > 0) {
    const node = stack.pop() as Node;
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    for (let i = 0; i < el.attributes.length; i++) {
      const attr = el.attributes.item(i) as Attr;
      if (attr.namespaceURI === DOC_REL_NS && ids.has(attr.value)) {
        doomed.add(strippedReferenceCarrier(el, attr, part));
      }
    }
    for (let c = el.firstChild; c; c = c.nextSibling) stack.push(c);
  }
  if (doomed.size === 0) return none;
  for (const el of doomed) {
    if (holdsRunText(el)) throw macroReferenceError(part, `${el.nodeName} holds text that removal would delete`);
  }
  for (const el of doomed) {
    let parent = el.parentNode;
    parent?.removeChild(el);
    while (parent && parent.nodeType === 1) {
      const p = parent as Element;
      const emptyContainer = p.namespaceURI === W_NS && (p.localName === 'pict' || p.localName === 'object');
      let hasElement = false;
      for (let c = p.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) hasElement = true;
      if (!emptyContainer || hasElement) break;
      parent = p.parentNode;
      parent?.removeChild(p);
    }
  }
  return { xml: serializeWithProlog(head, doc), removed: doomed.size };
}

/**
 * Removes `[Content_Types].xml` Override elements for stripped macro parts
 * (matched by PartName, any content type). Mirrors the comment-CT sweep.
 */
function stripMacroContentTypeOverrides(
  xml: string,
  removedPartNames: Set<string>
): { xml: string; removed: number } {
  assertNoForbiddenMarkup(xml, '[Content_Types].xml');
  const none = { xml, removed: 0 };
  if (removedPartNames.size === 0 || !xml.includes('Override')) return none;
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, '[Content_Types].xml');
  const list = doc.getElementsByTagNameNS(CT_NS, 'Override');
  const doomed: Element[] = [];
  for (let i = 0; i < list.length; i++) {
    const el = list.item(i) as Element;
    const partName = el.getAttribute('PartName');
    if (partName && removedPartNames.has(partName)) doomed.push(el);
  }
  if (doomed.length === 0) return none;
  for (const el of doomed) el.parentNode?.removeChild(el);
  return { xml: serializeWithProlog(head, doc), removed: doomed.length };
}

/**
 * Strips macro parts through the entry-store seam: macro bins, same-stem
 * companion XMLs beside a removed bin, and macro-only rel files (every
 * Relationship targets a removed part) are deleted; kept `.rels` files lose
 * their macro Relationship elements and `[Content_Types].xml` loses the
 * matching Overrides so no dangling reference survives.
 */
export function applyMacroStrip(store: MacroEntryStore): { removed: string[]; edited: string[] } {
  const names = store.names();
  const nameSet = new Set(names);
  const { parts, relsByFile } = collectMacroEvidence(names, (n) => store.readText(n));
  const partSet = new Set(parts);
  const remove = new Set<string>();
  for (const n of names) {
    if (partSet.has(n) && !n.toLowerCase().endsWith('.rels')) remove.add(n);
  }
  for (const b of [...remove]) {
    if (!b.toLowerCase().endsWith('.bin')) continue;
    const slash = b.lastIndexOf('/');
    const dir = slash >= 0 ? b.slice(0, slash + 1) : '';
    const stem = (slash >= 0 ? b.slice(slash + 1) : b).replace(/\.bin$/i, '');
    const companion = `${dir}${stem}.xml`;
    if (nameSet.has(companion)) remove.add(companion);
  }
  // The rels part of a removed part goes with it, and so does a VBA data part (word/vbaData.xml) that only
  // that rels part names. A package that keeps them has parts nothing points at.
  const removedVbaProject = [...remove].some((n) => isVbaProjectBinName(macroBasename(n)));
  for (const b of [...remove]) {
    const slash = b.lastIndexOf('/');
    const dir = slash >= 0 ? b.slice(0, slash + 1) : '';
    const relsName = `${dir}_rels/${slash >= 0 ? b.slice(slash + 1) : b}.rels`;
    if (!nameSet.has(relsName)) continue;
    const relsText = store.readText(relsName);
    remove.add(relsName);
    if (!relsText) continue;
    for (const rel of parseMacroRels(relsText)) {
      if (!/vbadata/i.test(rel.type) || /^[a-z][a-z0-9+.-]*:/i.test(rel.target)) continue;
      const segments = (rel.target.startsWith('/') ? rel.target.slice(1) : `${dir}${rel.target}`).split('/');
      const resolved: string[] = [];
      for (const seg of segments) {
        if (seg === '..') resolved.pop();
        else if (seg !== '.' && seg !== '') resolved.push(seg);
      }
      const target = resolved.join('/');
      if (nameSet.has(target)) remove.add(target);
    }
  }
  const removeBases = new Set<string>();
  for (const n of remove) {
    const b = macroBasename(n);
    if (b) removeBases.add(b);
  }
  // Relationship ids the strip takes away, per kept part: the part's XML must lose the elements that use them.
  const orphanedIds = new Map<string, Set<string>>();
  const noteOrphanedIds = (relsFile: string, ids: Iterable<string>): void => {
    const owner = relsOwnerPart(relsFile);
    if (!owner || !nameSet.has(owner) || remove.has(owner) || !/\.xml$/i.test(owner)) return;
    const set = orphanedIds.get(owner) ?? new Set<string>();
    for (const id of ids) if (id !== '') set.add(id);
    if (set.size > 0) orphanedIds.set(owner, set);
  };
  for (const [file, rels] of relsByFile) {
    if (remove.has(file) || rels.length === 0) continue;
    if (rels.every((r) => r.targetBase !== '' && removeBases.has(r.targetBase))) {
      remove.add(file);
      noteOrphanedIds(file, rels.map((r) => r.id));
    }
  }
  for (const n of remove) {
    try {
      store.remove(n);
    } catch {
      /* best-effort delete; a surviving entry is re-caught by the sweep below */
    }
  }
  const removed = [...remove].sort();
  const edited: string[] = [];
  for (const [file, rels] of relsByFile) {
    if (remove.has(file) || rels.length === 0) continue;
    const cur = store.readText(file);
    if (!cur) continue;
    const r = stripMacroRelationshipElements(cur, removeBases, file);
    if (r.xml !== cur) {
      store.writeText(file, r.xml);
      edited.push(file);
    }
    noteOrphanedIds(file, r.ids);
  }
  for (const [owner, ids] of orphanedIds) {
    const cur = store.readText(owner);
    if (!cur) continue;
    const r = stripDanglingMacroReferences(cur, ids, owner);
    if (r.xml !== cur) {
      store.writeText(owner, r.xml);
      if (!edited.includes(owner)) edited.push(owner);
    }
  }
  if (nameSet.has('[Content_Types].xml') && !remove.has('[Content_Types].xml')) {
    const cur = store.readText('[Content_Types].xml');
    if (cur) {
      const withSlash = new Set(removed.map((n) => `/${n}`));
      const r = stripMacroContentTypeOverrides(cur, withSlash);
      let ctXml = r.xml;
      if (removedVbaProject) {
        // Without its VBA project the main part is a plain document: a macro-enabled content type on a
        // package that has no macros makes Word refuse the file.
        ctXml = ctXml
          .replace('application/vnd.ms-word.document.macroEnabled.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
          .replace('application/vnd.ms-word.template.macroEnabledTemplate.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml');
        const binLeft = names.some((n) => !remove.has(n) && /\.bin$/i.test(n));
        if (!binLeft) ctXml = ctXml.replace(/<Default\b[^>]*\bContentType="application\/vnd\.ms-office\.vbaProject"[^>]*\/>/g, '');
      }
      if (ctXml !== cur) {
        store.writeText('[Content_Types].xml', ctXml);
        edited.push('[Content_Types].xml');
      }
    }
  }
  return { removed, edited: edited.sort() };
}

function isBodyPartName(name: string): boolean {
  return (
    name === 'word XML part' ||
    name === 'word/document.xml' ||
    /^word\/(header|footer|footnotes|endnotes).*\.xml$/.test(name)
  );
}

/** Comment-family parts: w:t paragraphs (split-run pass) + element text + carrier attributes. */
function isCommentFamilyPartName(name: string): boolean {
  return (
    name === 'word/comments.xml' ||
    name === 'word/commentsExtended.xml' ||
    name === 'word/people.xml'
  );
}

/** Embedded XML parts: ole companions and workbook XML snapshots beside bins. */
function isEmbeddingXmlPartName(name: string): boolean {
  return /^word\/embeddings\/.*\.xml$/i.test(name);
}

/** Embedded workbook packages: SpreadsheetML zips carrying sheet text. */
function isEmbeddingWorkbookPartName(name: string): boolean {
  return /^word\/embeddings\/.*\.xlsx$/i.test(name);
}

/** Non-w:t text carriers: customXml items, charts, embeddings, style-family parts. */
function isGenericTextPiiPartName(name: string): boolean {
  return (
    /^word\/customXml\/.*\.xml$/.test(name) ||
    /^word\/charts\/.*\.xml$/.test(name) ||
    isEmbeddingXmlPartName(name) ||
    isStyleFamilyPartName(name)
  );
}

/** Style-family parts: prose lives in name attributes (w:name/w:aliases w:val). */
function isStyleFamilyPartName(name: string): boolean {
  return (
    name === 'word/styles.xml' ||
    name === 'word/stylesWithEffects.xml' ||
    name === 'word/numbering.xml'
  );
}

/**
 * True when the whole value is a decimal number with a decimal point or an exponent
 * (`0.1234567890123`, `-6.23E-2`). Chart data and layout are stored this way. A card, phone or
 * social security number is never written like this, and a redaction marker inside a number makes
 * the value invalid, so such a value is not scanned. A plain integer is still scanned.
 */
function isDecimalNumberValue(value: string): boolean {
  return /^\s*[+-]?(?:\d+\.\d*|\.\d+|\d+(?=[eE]))(?:[eE][+-]?\d+)?\s*$/.test(value);
}

/**
 * Redacts PII inside element text nodes (`>text<`) for parts that do not
 * carry prose in `w:t` (charts `a:t`/`c:v`, customXml items, style text).
 * Tag markup and attribute values are never touched here.
 * Runs of `w:t` prose are skipped here because they belong to the
 * split-run aware `w:t` pass; scanning them in both places counts one
 * redaction twice when only counting and would redact twice otherwise.
 */
export function redactTextNodePii(xml: string, redact: boolean): { xml: string; count: number } {
  const r = withoutGuids(xml, (text) => {
    const done = redactTextNodes(text, redact);
    return { text: done.xml, count: done.count };
  });
  return { xml: r.text, count: r.count };
}

function redactTextNodes(xml: string, redact: boolean): { xml: string; count: number } {
  if (!xml.includes('>') || !xml.includes('<')) return { xml, count: 0 };
  const WT_SKIP_RE = /<w:t\b[^>]*>[\s\S]*?<\/w:t>/g;
  const scanGap = (gap: string): { text: string; count: number } => {
    let gapCount = 0;
    const out = gap.replace(/>([^<>]+)</g, (_match, text: string) => {
      // M2: element text takes the body scanner (labeled bare digits
      // included); unlabeled years/counts stay intact.
      if (isDecimalNumberValue(text)) return `>${text}<`;
      const { text: clean, count } = scanAndRedactBodyText(text, redact);
      gapCount += count;
      return `>${clean}<`;
    });
    return { text: out, count: gapCount };
  };
  let totalCount = 0;
  let out = '';
  let last = 0;
  let m: RegExpExecArray | null;
  const re = new RegExp(WT_SKIP_RE.source, 'g');
  while ((m = re.exec(xml)) !== null) {
    const gap = scanGap(xml.slice(last, m.index));
    totalCount += gap.count;
    out += gap.text + m[0];
    last = m.index + m[0].length;
  }
  const tail = scanGap(xml.slice(last));
  totalCount += tail.count;
  out += tail.text;
  return { xml: out, count: totalCount };
}

/**
 * Redacts PII inside double-quoted attribute values (e.g. people.xml
 * `w15:userId="jane@example.com"`). Element text and tag structure untouched.
 * Attribute scope adds the labeled-only bare-digit phone rule on top of the
 * shared email / formatted-phone / SSN / card patterns, so values such as
 * `descr="Phone: 5551234567"` redact while bare years/counts without a
 * label stay intact. Body `w:t` prose never takes this path.
 */
export function redactAttributePii(xml: string, redact: boolean): { xml: string; count: number } {
  const r = withoutGuids(xml, (text) => {
    const done = redactAttributeValues(text, redact);
    return { text: done.xml, count: done.count };
  });
  return { xml: r.text, count: r.count };
}

function redactAttributeValues(xml: string, redact: boolean): { xml: string; count: number } {
  if (!/=\s*["']/.test(xml)) return { xml, count: 0 };
  let totalCount = 0;
  const out = xml.replace(/(=\s*)(?:"([^"]*)"|'([^']*)')/g, (_match, eq: string, dq: string | undefined, sq: string | undefined) => {
    const quote = dq !== undefined ? '"' : "'";
    const value = dq ?? sq ?? '';
    if (isDecimalNumberValue(value)) return `${eq}${quote}${value}${quote}`;
    const { text: clean, count } = scanAndRedactAttributeValue(value, redact);
    totalCount += count;
    return `${eq}${quote}${clean}${quote}`;
  });
  return { xml: out, count: totalCount };
}

/**
 * Attribute-value scanner: shared patterns plus the labeled-only bare-digit
 * phone rule. Used by every attribute pass (comment/style carriers,
 * drawing alternative text, chart and customXml attributes). Body text
 * keeps the shared scanner without the labeled rule.
 */
function scanAndRedactAttributeValue(text: string, redact: boolean): { text: string; count: number } {
  const base = scanAndRedactPii(text, redact);
  const labeled = redactLabeledPhones(base.text, redact);
  return { text: labeled.text, count: base.count + labeled.count };
}

/** True for chart, customXml, and embedding XML parts (attribute values may carry prose). */
function isChartOrCustomXmlPartName(name: string): boolean {
  return (
    /^word\/customXml\/.*\.xml$/.test(name) ||
    /^word\/charts\/.*\.xml$/.test(name) ||
    isEmbeddingXmlPartName(name)
  );
}

/**
 * Redacts PII inside drawing alternative-text attributes (`descr`/`title`/
 * `name` on `wp:docPr` and `pic:cNvPr`/`cNvPr` companions) in document-family
 * parts. Only those three attributes on those tags are touched; all other
 * markup and structural attributes (ids, geometry) pass through untouched.
 * Field-code text (`w:instrText`) is already covered by the element-text
 * pass for the same parts and needs no separate step here.
 */
export function redactDrawingAltPii(xml: string, redact: boolean): { xml: string; count: number } {
  if (!xml.includes('docPr') && !xml.includes('cNvPr')) return { xml, count: 0 };
  if (!/=\s*["']/.test(xml)) return { xml, count: 0 };
  let totalCount = 0;
  const out = xml.replace(/<(?:wp:docPr|pic:cNvPr|cNvPr)\b(?:[^>"']|"[^"]*"|'[^']*')*>/g, (tag: string) => {
    return tag.replace(/\s+(descr|title|name)(\s*=\s*)(?:"([^"]*)"|'([^']*)')/g, (_m: string, attr: string, eq: string, dq: string | undefined, sq: string | undefined) => {
      const quote = dq !== undefined ? '"' : "'";
      const { text: clean, count } = scanAndRedactAttributeValue(dq ?? sq ?? '', redact);
      totalCount += count;
      return ` ${attr}${eq}${quote}${clean}${quote}`;
    });
  });
  return { xml: out, count: totalCount };
}

function scanAndRedactPii(text: string, redact: boolean): { text: string; count: number } {
  let count = 0;
  let out = text;

  const emailRe = new RegExp(EMAIL_RE.source, 'g');
  const emails = out.match(emailRe);
  if (emails) {
    count += emails.length;
    if (redact) {
      out = out.replace(emailRe, '[redacted]');
    }
  }

  const phoneRes = redactPhonesWithClauseGuard(out, redact);
  out = phoneRes.text;
  count += phoneRes.count;

  const ssnRe = new RegExp(SSN_RE.source, 'g');
  const ssns = out.match(ssnRe);
  if (ssns) {
    count += ssns.length;
    if (redact) {
      out = out.replace(ssnRe, '[redacted]');
    }
  }

  const cardRe = new RegExp(CREDIT_CARD_RE.source, 'g');
  const cards = out.match(cardRe);
  if (cards) {
    count += cards.length;
    if (redact) {
      out = out.replace(cardRe, '[redacted]');
    }
  }

  return { text: out, count };
}

/**
 * M2 body-text scanner: shared patterns plus labeled-only bare-digit rules
 * (labeled bare phones + labeled contiguous-9 SSN). Used by w:t fallback
 * runs outside any w:p and by non-w:t element text. Unlabeled years/counts
 * never match (label prefix required on the bare-digit branch).
 */
function scanAndRedactBodyText(text: string, redact: boolean): { text: string; count: number } {
  const base = scanAndRedactPii(text, redact);
  const labeled = redactLabeledBareBody(base.text, redact);
  return { text: labeled.text, count: base.count + labeled.count };
}

/** P0-7: Redact PII matches inside <w:t> tags in document body parts.
 *
 * Split-run evasion closure: Word freely splits one visible string across
 * adjacent runs (`<w:t>jane.doe@exa</w:t>…<w:t>mple.com</w:t>`), so per-run
 * scanning misses PII straddling a run boundary. This pass concatenates the
 * `w:t` texts within each `w:p`, scans the joined paragraph text, and maps
 * every match back onto the covered run slices (first slice keeps a single
 * `[redacted]` marker, continuation slices are cleared). Single-run matches
 * behave exactly as before. A fallback per-`w:t` pass covers runs outside any
 * `w:p` (no paragraph context to join). `redact: false` counts only.
 */
export function redactBodyPiiInWordText(xml: string, redact: boolean): { xml: string; count: number } {
  if (!xml.includes('<w:t')) return { xml, count: 0 };
  let totalCount = 0;
  const P_RE = /(<w:p\b[^>]*>)([\s\S]*?)(<\/w:p>)/g;
  const WT_RE = /(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g;
  const joined = xml.replace(P_RE, (_match, openTag: string, inner: string, closeTag: string) => {
    const { text, count } = redactSplitRunPiiInParagraph(inner, redact);
    totalCount += count;
    return `${openTag}${text}${closeTag}`;
  });
  // Fallback covers runs outside any w:p only (no paragraph context to join).
  // Earlier versions re-scanned every w:t here, so a counting pass reported
  // each in-paragraph hit twice while a redacting pass stayed quiet because
  // the marker text is inert. Splitting paragraph blocks from the gaps keeps
  // counting and redacting in agreement.
  const paraRe = new RegExp(P_RE.source, 'g');
  let out = '';
  let last = 0;
  let pm: RegExpExecArray | null;
  while ((pm = paraRe.exec(joined)) !== null) {
    const gap = joined.slice(last, pm.index);
    out += gap.replace(WT_RE, (_match, openTag: string, innerText: string, closeTag: string) => {
      // M2 fallback: runs outside any w:p take the body scanner (labeled
      // bare digits included).
      const { text, count } = scanAndRedactBodyText(innerText, redact);
      totalCount += count;
      return `${openTag}${text}${closeTag}`;
    });
    out += pm[0];
    last = pm.index + pm[0].length;
  }
  const tail = joined.slice(last);
  out += tail.replace(WT_RE, (_match, openTag: string, innerText: string, closeTag: string) => {
    const { text, count } = scanAndRedactBodyText(innerText, redact);
    totalCount += count;
    return `${openTag}${text}${closeTag}`;
  });
  return { xml: out, count: totalCount };
}

/** Joined-paragraph PII scan with span-accurate redaction across run slices. */
function redactSplitRunPiiInParagraph(inner: string, redact: boolean): { text: string; count: number } {
  if (!inner.includes('<w:t')) return { text: inner, count: 0 };
  const WT_RE = /(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g;
  const segs: Array<{ open: string; inner: string; close: string }> = [];
  let m: RegExpExecArray | null;
  const re = new RegExp(WT_RE.source, 'g');
  while ((m = re.exec(inner)) !== null) segs.push({ open: m[1], inner: m[2], close: m[3] });
  if (segs.length === 0) return { text: inner, count: 0 };
  let count = 0;
  const PATS = [EMAIL_RE, PHONE_RE, SSN_RE, CREDIT_CARD_RE];
  for (const pat of PATS) {
    // Rebuild the joined text + offset map from current slice contents so
    // earlier-type redactions cannot shift or double-count later types.
    let joined = '';
    const segStart: number[] = [];
    const owner: number[] = [];
    segs.forEach((s, i) => {
      segStart.push(joined.length);
      for (let k = 0; k < s.inner.length; k++) owner.push(i);
      joined += s.inner;
    });
    if (joined.length === 0) continue;
    const rx = new RegExp(pat.source, 'g');
    const rawHits: Array<{ s: number; e: number }> = [];
    let mm: RegExpExecArray | null;
    while ((mm = rx.exec(joined)) !== null) {
      if (mm[0].length === 0) {
        rx.lastIndex++;
        continue;
      }
      rawHits.push({ s: mm.index, e: mm.index + mm[0].length });
    }
    // Clause-citation guard applies to the phone pattern only; other
    // patterns keep every hit.
    const hits =
      pat === PHONE_RE ? rawHits.filter((h) => !isClauseCitedNumber(joined, h.s, h.e)) : rawHits;
    count += hits.length;
    if (redact) {
      // Reverse order: higher-offset edits never disturb lower-offset mappings.
      for (let h = hits.length - 1; h >= 0; h--) {
        const { s, e } = hits[h];
        if (e <= s || s < 0 || e > joined.length) continue;
        const firstSeg = owner[s];
        const lastSeg = owner[e - 1];
        if (firstSeg === undefined || lastSeg === undefined) continue;
        const firstOff = s - segStart[firstSeg];
        if (firstSeg === lastSeg) {
          const seg = segs[firstSeg];
          const lastOff = e - segStart[firstSeg];
          seg.inner = seg.inner.slice(0, firstOff) + '[redacted]' + seg.inner.slice(lastOff);
        } else {
          const lastOff = e - segStart[lastSeg];
          segs[lastSeg].inner = segs[lastSeg].inner.slice(lastOff);
          for (let i = lastSeg - 1; i > firstSeg; i--) segs[i].inner = '';
          segs[firstSeg].inner = segs[firstSeg].inner.slice(0, firstOff) + '[redacted]';
        }
      }
    }
  }
  let idx = 0;
  const out = inner.replace(new RegExp(WT_RE.source, 'g'), () => {
    const s = segs[idx++];
    return `${s.open}${s.inner}${s.close}`;
  });
  // M2 labeled bare-digit pass (split-run aware, digits-only spans so the
  // label survives): rebuild from current slices, then redact digit spans.
  {
    let joined = '';
    const segStart: number[] = [];
    const owner: number[] = [];
    segs.forEach((s, i) => {
      segStart.push(joined.length);
      for (let k = 0; k < s.inner.length; k++) owner.push(i);
      joined += s.inner;
    });
    if (joined.length > 0) {
      const hits = labeledBareDigitSpans(joined);
      count += hits.length;
      if (redact) {
        for (let h = hits.length - 1; h >= 0; h--) {
          const { s, e } = hits[h];
          if (e <= s || s < 0 || e > joined.length) continue;
          const firstSeg = owner[s];
          const lastSeg = owner[e - 1];
          if (firstSeg === undefined || lastSeg === undefined) continue;
          const firstOff = s - segStart[firstSeg];
          if (firstSeg === lastSeg) {
            const seg = segs[firstSeg];
            const lastOff = e - segStart[firstSeg];
            seg.inner = seg.inner.slice(0, firstOff) + '[redacted]' + seg.inner.slice(lastOff);
          } else {
            const lastOff = e - segStart[lastSeg];
            segs[lastSeg].inner = segs[lastSeg].inner.slice(lastOff);
            for (let i = lastSeg - 1; i > firstSeg; i--) segs[i].inner = '';
            segs[firstSeg].inner = segs[firstSeg].inner.slice(0, firstOff) + '[redacted]';
          }
        }
      }
      if (redact && hits.length > 0) {
        let ridx = 0;
        return {
          text: inner.replace(new RegExp(WT_RE.source, 'g'), () => {
            const s = segs[ridx++];
            return `${s.open}${s.inner}${s.close}`;
          }),
          count,
        };
      }
    }
  }
  return { text: out, count };
}

export function sanitizeDocumentXml(
  xml: string,
  opts?: SanitizeOptions,
  partName = 'word XML part',
  hooks?: RevisionCommentHooks
): {
  xml: string;
  removedRSIDs: number;
  purgedAuthors: number;
  acceptedRevisions: number;
  unresolvedRevisions: UnresolvedRevision[];
  revisionByKind: Record<string, number>;
  strippedCommentRefs: number;
  bodyPII: number;
  peoplePII: number;
  removedComments?: number[];
} {
  assertNoForbiddenMarkup(xml, partName);
  const o = resolveOptions(opts);
  let out = xml;
  let removedRSIDs = 0;
  let purgedAuthors = 0;
  if (o.purgeRSIDs) {
    const hits = out.match(RSID_ATTR_RE);
    removedRSIDs += hits ? hits.length : 0;
    out = out.replace(RSID_ATTR_RE, '');
    // settings.xml rsid list (<w:rsid w:val="…"/> + <w:rsidRoot w:val="…"/> elements).
    const eHits = out.match(RSID_ELEM_RE);
    removedRSIDs += eHits ? eHits.length : 0;
    out = out.replace(RSID_ELEM_RE, '');
    // Strip the now-empty <w:rsids></w:rsids> wrapper cleanly (incl. whitespace).
    out = out.replace(RSIDS_EMPTY_RE, '');
    out = out.replace(RSIDS_SELF_CLOSING_RE, '');
  }
  if (o.purgeAuthors) {
    const replacement = escapeXmlAttr(o.replacementAuthor);
    const aHits = out.match(AUTHOR_ATTR_RE);
    purgedAuthors += aHits ? aHits.length : 0;
    // F3: preserve the matched prefix (w: vs w15:) via replace callback so
    // word/people.xml keeps w15:author (never rewrite to w:author).
    out = out.replace(AUTHOR_ATTR_RE, (_m: string, prefix: string) => ` ${prefix}:author="${replacement}"`);
    const iHits = out.match(INITIALS_ATTR_RE);
    purgedAuthors += iHits ? iHits.length : 0;
    const initials = escapeXmlAttr(
      o.replacementAuthor
        .split(/[\s._-]+/)
        .filter(Boolean)
        .map((s) => s[0])
        .join('')
        .slice(0, 4)
        .toUpperCase() || 'A'
    );
    out = out.replace(INITIALS_ATTR_RE, ` w:initials="${initials}"`);
    // people.xml: a person whose providerId is "None" has no account behind it, so Word and ASTra keep the
    // display name itself in w15:userId. The author pass must replace it too, or the name survives. An id
    // of a real provider (AD, Windows Live, ...) is an account id and stays with the PII pass.
    if (partName === 'word/people.xml') {
      out = out.replace(PRESENCE_INFO_TAG_RE, (tag: string) => {
        if (!PRESENCE_PROVIDER_NONE_RE.test(tag)) return tag;
        return tag.replace(PRESENCE_USERID_RE, (_m: string, open: string) => {
          purgedAuthors += 1;
          // The schema requires a non-empty userId, and the default replacement author is empty.
          return `${open}"${replacement === '' ? 'Anonymous' : replacement}"`;
        });
      });
    }
  }
  let acceptedRevisions = 0;
  let unresolvedRevisions: UnresolvedRevision[] = [];
  let revisionByKind: Record<string, number> = {};
  let strippedCommentRefs = 0;
  let removedComments: number[] | undefined;
  if (o.acceptAllRevisions || o.stripComments) {
    const r = applyRevisionAndCommentPass(out, o, partName, hooks);
    removedComments = r.removedComments;
    out = r.xml;
    acceptedRevisions = r.acceptedRevisions;
    unresolvedRevisions = r.unresolvedRevisions;
    revisionByKind = r.revisionByKind;
    strippedCommentRefs = r.strippedCommentRefs;
  }
  let bodyPII = 0;
  // The list of commenters (names and account ids such as an email or a Windows SID) is metadata, not text: it goes with the other metadata.
  let peoplePII = 0;
  if (o.purgePII && partName === 'word/people.xml') {
    // The account behind a person (an email, a SID, a Windows Live id, ...) identifies them whatever it looks like. A person with no
    // provider keeps the name there, which the author pass has already replaced.
    out = out.replace(PRESENCE_INFO_TAG_RE, (tag: string) =>
      PRESENCE_PROVIDER_NONE_RE.test(tag)
        ? tag
        : tag.replace(PRESENCE_USERID_RE, (whole: string, open: string) => {
            if (/\[redacted\]/.test(whole)) return whole;
            peoplePII += 1;
            return `${open}"[redacted]"`;
          })
    );
    const text = redactTextNodePii(out, true);
    const attributes = redactAttributePii(text.xml, true);
    out = attributes.xml;
    peoplePII += text.count + attributes.count;
  }
  // Data stored beside the document (content-control values, server metadata) is never on the page: it is cleaned with the metadata.
  if (o.purgePII && partName.startsWith('customXml/') && !/\/itemProps\d*\.xml$|\.rels$/.test(partName) && !(hooks?.shown?.has(partName) && !o.purgeBodyPII)) {
    const text = redactTextNodePii(out, true);
    const attributes = redactAttributePii(text.xml, true);
    out = attributes.xml;
    peoplePII += text.count + attributes.count;
    if (o.zeroRetention) out = out.replace(/(<([\w.-]*:)?(?:owner|author|editor|createdBy|modifiedBy)\b[^>]*>)[^<]*(?=<\/)/gi, '$1');
  }
  // Variables a macro or add-in stored, and the path of the attached template (which names the user's folder), are never on the page.
  if (o.purgeAuthors && partName === 'word/settings.xml') {
    out = removeElements(removeElements(out, 'docVars').xml, 'attachedTemplate').xml;
  }
  if (o.purgeBodyPII && partName !== 'word/people.xml') {
    if (isBodyPartName(partName) || isCommentFamilyPartName(partName)) {
      // w:t prose (split-run aware) first; markers are PII-inert so the
      // follow-up passes never double-count.
      const piiRes = redactBodyPiiInWordText(out, true);
      out = piiRes.xml;
      bodyPII += piiRes.count;
      // Non-w:t carriers: field-code text (including w:instrText), delText,
      // comment metadata text.
      const textRes = redactTextNodePii(out, true);
      out = textRes.xml;
      bodyPII += textRes.count;
      if (isCommentFamilyPartName(partName)) {
        // people.xml w15:userId and comment carrier attributes.
        const attrRes = redactAttributePii(out, true);
        out = attrRes.xml;
        bodyPII += attrRes.count;
      }
      if (isBodyPartName(partName)) {
        // Drawing alternative text: descr/title/name on wp:docPr and
        // pic:cNvPr companions. Targeted to those attributes only so
        // structural ids and geometry stay intact.
        const altRes = redactDrawingAltPii(out, true);
        out = altRes.xml;
        bodyPII += altRes.count;
      }
    } else if (isGenericTextPiiPartName(partName)) {
      // charts (a:t/c:v), customXml items, style-family element text.
      // Style-family parts additionally scan name attributes (w:name/w:val
      // carry the prose there). Chart and customXml parts scan attribute
      // values with the attribute scanner (labeled-only bare digits, so
      // item ids and numeric format attrs without a label stay intact).
      const textRes = redactTextNodePii(out, true);
      out = textRes.xml;
      bodyPII += textRes.count;
      if (isStyleFamilyPartName(partName)) {
        const attrRes = redactAttributePii(out, true);
        out = attrRes.xml;
        bodyPII += attrRes.count;
      } else if (isChartOrCustomXmlPartName(partName)) {
        const attrRes = redactAttributePii(out, true);
        out = attrRes.xml;
        bodyPII += attrRes.count;
      }
    }
  }
  return { xml: out, removedRSIDs, purgedAuthors, acceptedRevisions, unresolvedRevisions, revisionByKind, strippedCommentRefs, bodyPII, peoplePII, ...(removedComments?.length ? { removedComments } : {}) };
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

// Comment part graph. Relationship types + content types mirror
// ooxml/comments.ts (duplicated here so the sanitizer stays dependency-free).
const COMMENT_REL_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
  'http://schemas.microsoft.com/office/2011/relationships/people',
  'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
  'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
]);
const COMMENT_PART_NAMES = [
  'word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml', 'word/people.xml',
];
const COMMENT_PART_CTS = new Map([
  ['/word/comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'],
  [
    '/word/commentsExtended.xml',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
  ],
  ['/word/commentsIds.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml'],
  ['/word/commentsExtensible.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml'],
  ['/word/people.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml'],
]);
const COMMENT_REF_LOCALS = ['commentRangeStart', 'commentRangeEnd', 'commentReference'];

/** Fail-closed DOM parse: throws E_VALIDATION on malformed XML (never silent clean). */
function parseFailClosedXml(body: string, context: string): Document {
  assertNoForbiddenMarkup(body, context);
  let firstMsg = '';
  let sawIssue = false;
  try {
    const doc = new DOMParser({
      errorHandler: {
        warning(msg: string) {
          sawIssue = true;
          if (!firstMsg) firstMsg = String(msg).slice(0, 200);
        },
        error(msg: string) {
          sawIssue = true;
          if (!firstMsg) firstMsg = String(msg).slice(0, 200);
        },
        fatalError(msg: string) {
          sawIssue = true;
          if (!firstMsg) firstMsg = String(msg).slice(0, 200);
        },
      },
    }).parseFromString(body, 'text/xml');
    if (sawIssue) {
      throw new Error(
        `E_VALIDATION: malformed XML in ${context} cannot be safely sanitized (${firstMsg}). ` +
          `Remedy: repair the part XML or re-save the document in Word before sanitizing.`
      );
    }
    if (!doc || !doc.documentElement) {
      throw new Error(
        `E_VALIDATION: malformed XML in ${context} cannot be safely sanitized (unparseable). ` +
          `Remedy: repair the part XML or re-save the document in Word before sanitizing.`
      );
    }
    const perrs = doc.getElementsByTagName('parsererror');
    if (perrs && perrs.length > 0) {
      throw new Error(
        `E_VALIDATION: malformed XML in ${context} cannot be safely sanitized (parsererror). ` +
          `Remedy: repair the part XML or re-save the document in Word before sanitizing.`
      );
    }
    return doc;
  } catch (err) {
    if (err instanceof Error && err.message.includes('E_VALIDATION')) throw err;
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(
      `E_VALIDATION: malformed XML in ${context} cannot be safely sanitized (${msg.slice(0, 200)}). ` +
        `Remedy: repair the part XML or re-save the document in Word before sanitizing.`
    );
  }
}

function splitXmlProlog(xml: string): { head: string; body: string } {
  const m = /^(\s*<\?xml[^?]*\?>\s*)/.exec(xml);
  if (!m) return { head: '', body: xml };
  return { head: m[1], body: xml.slice(m[1].length) };
}

function serializeWithProlog(head: string, doc: Document): string {
  return head + new XMLSerializer().serializeToString(doc);
}

function firstEl(doc: Document, ns: string, local: string): Element | null {
  const list = doc.getElementsByTagNameNS(ns, local);
  return list.length > 0 ? (list.item(0) as Element | null) : null;
}

/** Removes all comment reference elements (range start/end + reference runs). */
function stripCommentRefsInDom(doc: Document): number {
  let count = 0;
  for (const local of COMMENT_REF_LOCALS) {
    let el: Element | null;
    while ((el = firstEl(doc, W_NS, local)) !== null) {
      el.parentNode?.removeChild(el);
      count++;
      if (count > 1000000) break;
    }
  }
  return count;
}

/**
 * Every revision element and marker that carries reviewer identity or deleted content. Kept apart from
 * REVISION_TAGS on purpose: this list defines what must not survive a privacy sanitize. The sanitizer
 * recognizes exactly these names and makes no claim about extensions it does not know.
 */
const RESIDUAL_REVISION_MARKUP: ReadonlySet<string> = new Set([
  'ins', 'del', 'moveFrom', 'moveTo',
  'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
  'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd',
  'cellIns', 'cellDel', 'cellMerge',
  'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'tblGridChange',
  'tcPrChange', 'trPrChange', 'tPrChange', 'numberingChange',
]);

/** Names of revision elements left in a document, with counts, for the error message. */
function residualRevisionMarkup(doc: Document): string[] {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const counts = new Map<string, number>();
  for (const el of Array.from(doc.getElementsByTagName('*'))) {
    const local = el.localName || el.tagName.split(':').pop() || '';
    if (!RESIDUAL_REVISION_MARKUP.has(local)) continue;
    if (el.namespaceURI !== W && !el.tagName.startsWith('w:')) continue;
    counts.set(local, (counts.get(local) ?? 0) + 1);
  }
  return [...counts].map(([name, count]) => `${count} ${name}`);
}

/**
 * Shared revision/comment pass for every word XML part (document, headers,
 * footers, styles, numbering, …). Returns the input string untouched
 * (byte-identical) when there is nothing to change. Fail-closed: malformed
 * XML under an active flag throws E_VALIDATION (never a silent clean report).
 */
/** What the package-level sanitizer lends the per-part pass so comments follow the paragraphs that accepting revisions removes. */
interface RevisionCommentHooks {
  /** Whether comment threads anchored wholly inside removed text may go with it (see resolveRevisions). */
  commentsOk?: (ids: number[]) => boolean;
  /** Data parts whose values a content control shows on the page: they are part of the text, and Word copies them back onto it. */
  shown?: ReadonlySet<string>;
}

/** The `customXml` items that a content control of the document, a header or a footer is bound to. */
function boundDataParts(files: ReadonlyMap<string, Buffer>): Set<string> {
  const bound = new Set<string>();
  const stores = new Set<string>();
  for (const [name, data] of files) {
    if (!name.startsWith('word/') || !name.endsWith('.xml')) continue;
    for (const match of data.toString('utf8').matchAll(/storeItemID\s*=\s*["']([^"']+)["']/g)) stores.add(match[1].toUpperCase());
  }
  if (stores.size === 0) return bound;
  for (const [name, data] of files) {
    const rels = /^customXml\/_rels\/([^/]+)\.rels$/.exec(name);
    if (!rels) continue;
    for (const match of data.toString('utf8').matchAll(/Target\s*=\s*["']([^"']+)["']/g)) {
      const props = resolvePartName(match[1]!, `customXml/${rels[1]}`) ?? '';
      const id = /itemID\s*=\s*["']([^"']+)["']/.exec(files.get(props)?.toString('utf8') ?? '')?.[1];
      if (id !== undefined && stores.has(id.toUpperCase())) bound.add(`customXml/${rels[1]}`);
    }
  }
  return bound;
}

const decodeCharacterReferences = (value: string): string =>
  value.replace(/&#(x[0-9a-fA-F]{1,6}|[0-9]{1,7});/g, (all, code: string) => {
    const point = code[0] === 'x' ? parseInt(code.slice(1), 16) : Number(code);
    return point <= 0x10ffff ? String.fromCodePoint(point) : all;
  });

/** The data stores through which a content control shows a document property. */
const PROPERTY_STORES: Record<string, string> = {
  'docProps/core.xml': '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}',
  'docProps/app.xml': '{6668398D-A668-4E3E-A5EB-62B293D839F1}',
};

/**
 * Unbinds the content controls that show a property of a part that was changed. The control keeps its text, which is text of the page;
 * left bound, Word would copy the emptied property over it.
 */
function unbindProperties(files: Map<string, Buffer>, changedParts: ReadonlySet<string>, touched: Set<string>): void {
  const stores = new Set(Object.entries(PROPERTY_STORES).flatMap(([part, store]) => (changedParts.has(part) ? [store] : [])));
  if (stores.size === 0) return;
  for (const [name, data] of files) {
    if (!name.startsWith('word/') || !name.endsWith('.xml')) continue;
    const xml = data.toString('utf8');
    // The element, empty or with an end tag (comments between them), a `>` inside a value of an attribute included.
    const next = xml.replace(/<((?:[\w.-]+:)?dataBinding)\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>(?:\s|<!--[\s\S]*?-->)*<\/\1\s*>)/g, (element) => {
      // Attribute by attribute: an XPath may itself name a storeItemID. A value may be written with character references.
      const attributes = [...element.matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)];
      const bound = attributes.some(([, name, double, single]) => /(^|:)storeItemID$/.test(name!) && stores.has(decodeCharacterReferences(double ?? single ?? '').toUpperCase()));
      return bound ? '' : element;
    });
    if (next === xml) continue;
    files.set(name, Buffer.from(next, 'utf8'));
    touched.add(name);
  }
}

/**
 * Removes the preview picture of the document, with its relationship and content type. It shows the first page as it was when the file was
 * saved, with everything that sanitize takes out still on it. A picture that the body uses as well stays, without the preview relationship.
 */
function dropThumbnails(files: Map<string, Buffer>, touched: Set<string>): void {
  // Part names are not told apart by capitals.
  const known = new Map([...files.keys()].map((name) => [name.toLowerCase(), name]));
  const names = new Set([...files.keys()].filter((name) => /^docProps\/thumbnail\.[^/]+$/i.test(name)));
  const rels = files.get('_rels/.rels')?.toString('utf8');
  if (rels !== undefined) {
    const next = removeElements(rels, 'Relationship', (element) => {
      if (!/\bType\s*=\s*(["'])[^"']*\/metadata\/thumbnail\1/.test(element)) return false;
      const target = /\bTarget\s*=\s*(["'])([^"']*)\1/.exec(element)?.[2];
      const part = target === undefined ? null : resolvePartName(decodeCharacterReferences(target), '');
      const name = part === null ? undefined : known.get(part.toLowerCase());
      if (name !== undefined) names.add(name);
      return true;
    }).xml;
    if (next !== rels) {
      files.set('_rels/.rels', Buffer.from(next, 'utf8'));
      touched.add('_rels/.rels');
    }
  }
  if (names.size === 0) return;
  for (const [relsName, data] of files) {
    const source = /^(.*?)_rels\/([^/]*)\.rels$/i.exec(relsName);
    if (!source || relsName === '_rels/.rels') continue;
    for (const match of data.toString('utf8').matchAll(/\bTarget\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
      const part = resolvePartName(decodeCharacterReferences(match[1] ?? match[2] ?? ''), `${source[1]}${source[2]}`);
      const used = part === null ? undefined : known.get(part.toLowerCase());
      if (used !== undefined) names.delete(used);
    }
  }
  for (const name of names) if (files.delete(name)) touched.add(name);
  const types = files.get('[Content_Types].xml')?.toString('utf8');
  if (types === undefined) return;
  const gone = new Set([...names].map((name) => name.toLowerCase()));
  const next = removeElements(types, 'Override', (element) => gone.has((/\bPartName\s*=\s*(["'])\/?([^"']*)\1/.exec(element)?.[2] ?? '').toLowerCase())).xml;
  if (next === types) return;
  files.set('[Content_Types].xml', Buffer.from(next, 'utf8'));
  touched.add('[Content_Types].xml');
}

function applyRevisionAndCommentPass(
  xml: string,
  o: { acceptAllRevisions: boolean; stripComments: boolean },
  context = 'word XML part',
  hooks?: RevisionCommentHooks
): { xml: string; acceptedRevisions: number; unresolvedRevisions: UnresolvedRevision[]; revisionByKind: Record<string, number>; strippedCommentRefs: number; removedComments?: number[] } {
  assertNoForbiddenMarkup(xml, context);
  const none = { xml, acceptedRevisions: 0, unresolvedRevisions: [] as UnresolvedRevision[], revisionByKind: {} as Record<string, number>, strippedCommentRefs: 0 };
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, context);
  let acceptedRevisions = 0;
  let unresolvedRevisions: UnresolvedRevision[] = [];
  let revisionByKind: Record<string, number> = {};
  let strippedCommentRefs = 0;
  let modifiedRevisions = false;
  let removedComments: number[] | undefined;
  if (o.acceptAllRevisions) {
    const result = resolveRevisions([doc], 'accept', { removeDeletedCells: true, part: context, ...(hooks?.commentsOk ? { commentsOk: hooks.commentsOk } : {}) });
    removedComments = result.removedComments;
    acceptedRevisions = result.resolved;
    unresolvedRevisions = result.unresolved;
    revisionByKind = result.byKind;
    if (acceptedRevisions > 0) modifiedRevisions = true;
    // Fail closed. Anything the resolver could not handle still holds deleted text or reviewer
    // metadata, so the sanitizer returns no file instead of a partly cleaned one.
    const residual = residualRevisionMarkup(doc);
    if (residual.length) {
      throw Object.assign(new Error(
        `E_VALIDATION: Cannot sanitize ${context}: revision markup remains that accept-all cannot resolve safely (${residual.join(', ')}). ` +
        'Remedy: accept or reject these revisions in Word, then sanitize again (or set stripComments when the cause is a comment that is also anchored outside the removed text). Sanitizing without acceptAllRevisions can leave deleted content and author names and dates in the file.'
      ), { code: 'E_VALIDATION' });
    }
  }
  if (o.stripComments) strippedCommentRefs = stripCommentRefsInDom(doc);
  if (!modifiedRevisions && strippedCommentRefs === 0) return { ...none, unresolvedRevisions, revisionByKind };
  return {
    xml: serializeWithProlog(head, doc),
    acceptedRevisions,
    unresolvedRevisions,
    revisionByKind,
    strippedCommentRefs,
    ...(removedComments?.length ? { removedComments } : {}),
  };
}

/**
 * Removes `Override` elements for dropped comment parts from
 * `[Content_Types].xml`. Returns input untouched when nothing matches.
 */
function stripCommentContentTypes(xml: string, droppedPartNames: Set<string>): { xml: string; removed: number } {
  assertNoForbiddenMarkup(xml, '[Content_Types].xml');
  const none = { xml, removed: 0 };
  if (droppedPartNames.size === 0 || !xml.includes('Override')) return none;
  const targets = new Set<string>();
  for (const name of droppedPartNames) targets.add(`/${name}`);
  let hit = false;
  for (const t of targets) {
    if (xml.includes(t)) {
      hit = true;
      break;
    }
  }
  if (!hit) return none;
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, '[Content_Types].xml');
  const list = doc.getElementsByTagNameNS(CT_NS, 'Override');
  const doomed: Element[] = [];
  for (let i = 0; i < list.length; i++) {
    const el = list.item(i) as Element;
    const partName = el.getAttribute('PartName');
    if (partName && targets.has(partName) && COMMENT_PART_CTS.has(partName)) doomed.push(el);
  }
  if (doomed.length === 0) return none;
  for (const el of doomed) el.parentNode?.removeChild(el);
  return { xml: serializeWithProlog(head, doc), removed: doomed.length };
}

/**
 * Removes comment `Relationship` entries (comments/commentsExtended/people
 * types whose target is a dropped part) from a `.rels` part. Both the type
 * AND the target must match, so unrelated rels are never touched.
 */
function stripCommentRelationships(
  xml: string,
  droppedPartNames: Set<string>,
  context = 'word/_rels/*.rels'
): { xml: string; removed: number } {
  assertNoForbiddenMarkup(xml, context);
  const none = { xml, removed: 0 };
  if (droppedPartNames.size === 0 || !xml.includes('Relationship')) return none;
  const basenames = new Set<string>();
  for (const name of droppedPartNames) {
    const base = name.split('/').pop();
    if (base) basenames.add(base);
  }
  const { head, body } = splitXmlProlog(xml);
  const doc = parseFailClosedXml(body, context);
  const list = doc.getElementsByTagNameNS(REL_NS, 'Relationship');
  const doomed: Element[] = [];
  for (let i = 0; i < list.length; i++) {
    const el = list.item(i) as Element;
    const type = el.getAttribute('Type');
    const target = el.getAttribute('Target');
    if (!type || !target || !COMMENT_REL_TYPES.has(type)) continue;
    const base = target.split('/').pop();
    if (base && basenames.has(base)) doomed.push(el);
  }
  if (doomed.length === 0) return none;
  for (const el of doomed) el.parentNode?.removeChild(el);
  return { xml: serializeWithProlog(head, doc), removed: doomed.length };
}

/** An element by its local name: with any prefix, any attributes, and written with content or as an empty tag. */
const elementRe = (local: string): RegExp =>
  new RegExp(`(<((?:[\\w.-]+:)?${local})(?=[\\s/>])(?:[^>"'/]|"[^"]*"|'[^']*'|/(?!>))*)(?:/>|>([\\s\\S]*?)(</\\2\\s*>))`, 'g');

/** Sets the content of every element of this local name; an empty tag has none and stays. */
function replaceTagText(xml: string, local: string, replacement: string): { xml: string; count: number } {
  let count = 0;
  const out = xml.replace(elementRe(local), (whole, open: string, _name, inner: string | undefined, close: string | undefined) => {
    if (inner === undefined) return whole;
    count += 1;
    return `${open}>${replacement}${close}`;
  });
  return { xml: out, count };
}

function removeElements(xml: string, local: string, only: (element: string) => boolean = () => true): { xml: string; count: number } {
  let count = 0;
  const out = xml.replace(elementRe(local), (whole) => {
    if (!only(whole)) return whole;
    count += 1;
    return '';
  });
  return { xml: out, count };
}

const GUID_RE = /\{?[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}?/g;

/** Runs a redaction with every GUID set aside: its digit groups look like phone and card numbers, and a changed GUID breaks the file. */
function withoutGuids<T extends { text: string }>(input: string, redact: (text: string) => T): T {
  const held: string[] = [];
  const result = redact(input.replace(GUID_RE, (guid) => `\uE000${held.push(guid) - 1}\uE001`));
  return { ...result, text: result.text.replace(/\uE000(\d+)\uE001/g, (_mark, n: string) => held[Number(n)]) };
}

/** Personal data anywhere in a property part, identifiers left alone. */
function redactPropertyText(xml: string): { text: string; count: number } {
  return withoutGuids(xml, (input) => {
    let text = input;
    let count = 0;
    const swap = (re: RegExp) => {
      count += text.match(re)?.length ?? 0;
      text = text.replace(re, '[redacted]');
    };
    swap(new RegExp(EMAIL_RE.source, 'g'));
    const phones = redactPhonesWithClauseGuard(text, true);
    count += phones.count;
    text = phones.text;
    swap(new RegExp(SSN_RE.source, 'g'));
    swap(new RegExp(CREDIT_CARD_RE.source, 'g'));
    return { text, count };
  });
}

export function sanitizeCorePropertiesXml(
  xml: string,
  opts?: SanitizeOptions
): { xml: string; purgedAuthors: number; purgedPII: number } {
  assertNoForbiddenMarkup(xml, 'docProps/core.xml');
  const o = resolveOptions(opts);
  let out = xml;
  let purgedAuthors = 0;
  let purgedPII = 0;
  // PII first (on the original values) so emails/phones inside author fields
  // are counted before the author replacement overwrites them; then authors.
  if (o.purgePII) {
    const r = redactPropertyText(out);
    out = r.text;
    purgedPII += r.count;
  }
  if (o.purgeAuthors) {
    const replacement = escapeXmlAttr(o.replacementAuthor);
    if (o.zeroRetention) {
      // Zero-retention: empty authorship instead of stamping a replacement
      // author — no attribution string survives. Counts stay honest.
      for (const tag of ['creator', 'lastModifiedBy']) {
        const r = replaceTagText(out, tag, '');
        out = r.xml;
        purgedAuthors += r.count;
      }
    } else {
      for (const tag of ['creator', 'lastModifiedBy']) {
        const r = replaceTagText(out, tag, replacement);
        out = r.xml;
        purgedAuthors += r.count;
      }
    }
  }
  // P0-7: In docProps/core.xml: Under zeroRetention: true (or when purging metadata), purge dc:title, dc:subject, cp:keywords, dc:description, cp:category.
  // Zero-retention additionally empties revision stamps (dcterms:created,
  // dcterms:modified, cp:revision) — timestamps and revision counts identify
  // editing sessions and must not survive a zero-retention export.
  if (o.zeroRetention) {
    for (const tag of ['title', 'subject', 'keywords', 'description', 'category', 'revision']) {
      const r = replaceTagText(out, tag, '');
      out = r.xml;
      purgedAuthors += r.count;
    }
    // An empty dcterms:created / dcterms:modified is not a valid W3CDTF date and
    // Word refuses to open the file ("The file appears to be corrupted"). Both
    // elements are optional in core properties, so remove them instead.
    for (const tag of ['created', 'modified', 'lastPrinted', 'contentStatus', 'identifier', 'version']) {
      const r = removeElements(out, tag);
      out = r.xml;
      purgedAuthors += r.count;
    }
  }
  return { xml: out, purgedAuthors, purgedPII };
}

export function sanitizeAppPropertiesXml(
  xml: string,
  opts?: SanitizeOptions
): { xml: string; purgedAuthors: number; purgedPII: number } {
  assertNoForbiddenMarkup(xml, 'docProps/app.xml');
  const o = resolveOptions(opts);
  let out = xml;
  let purgedAuthors = 0;
  let purgedPII = 0;
  // Same ordering as core props: PII on originals first, then authors.
  if (o.purgePII) {
    const r = redactPropertyText(out);
    out = r.text;
    purgedPII += r.count;
  }
  if (o.purgeAuthors) {
    // The name of the program that made the file marks it as one whose title and creator ASTra may fill in at a later
    // save. A file whose identity was removed must not be filled again.
    out = removeElements(out, 'Application', (element) => />\s*ASTra\s*</i.test(element)).xml;
    const replacement = escapeXmlAttr(o.replacementAuthor);
    for (const tag of ['Company', 'Manager']) {
      const r = replaceTagText(out, tag, o.zeroRetention ? '' : replacement);
      out = r.xml;
      purgedAuthors += r.count;
    }
  }
  // The template a file was made from and the minutes spent editing it say who worked on it and how.
  if (o.zeroRetention) {
    // The last two lists repeat the title that core.xml no longer has, and belong together.
    for (const tag of ['Template', 'TotalTime', 'HyperlinkBase', 'HeadingPairs', 'TitlesOfParts']) out = removeElements(out, tag).xml;
  }
  return { xml: out, purgedAuthors, purgedPII };
}

/**
 * Redacts PII inside docProps/custom.xml string values.
 *
 * Custom properties are user-defined (<property name="…"><vt:lpwstr>…</vt:lpwstr>)
 * so there are no fixed author tags to overwrite — the purge is PII-only
 * (email / phone / SSN / credit-card patterns → '[redacted]') applied across the part. Returned
 * purgedAuthors is always 0 (kept for report-shape consistency with core/app).
 */
export function sanitizeCustomPropertiesXml(
  xml: string,
  opts?: SanitizeOptions
): { xml: string; purgedAuthors: number; purgedPII: number } {
  assertNoForbiddenMarkup(xml, 'docProps/custom.xml');
  const o = resolveOptions(opts);
  let out = xml;
  if (o.purgeAuthors) out = removeElements(out, 'property', (element) => /\bname\s*=\s*(["'])AstraTemplate\1/.test(element)).xml;
  // Custom properties are whatever somebody typed (a client, a matter, a person): document properties all go.
  if (o.zeroRetention) out = removeElements(out, 'property').xml;
  let purgedPII = 0;
  if (o.purgePII) {
    const r = redactPropertyText(out);
    out = r.text;
    purgedPII += r.count;
  }
  return { xml: out, purgedAuthors: 0, purgedPII };
}

/**
 * Strips JPEG EXIF/XMP (APP1) and Photoshop IRB (APP13) segments.
 * Walks markers without decoding scan data; returns the original buffer
 * untouched when it is not a JPEG. Bounded: single linear pass, O(n) time,
 * O(1) extra segments retained.
 */
export function stripJpegExif(buf: Buffer): { buf: Buffer; strippedBytes: number } {
  if (buf.length < 4 || buf[0] !== 0xff || buf[1] !== 0xd8) return { buf, strippedBytes: 0 };
  const out: Buffer[] = [buf.subarray(0, 2)];
  let strippedBytes = 0;
  let pos = 2;
  const isExifApp1 = (payload: Buffer): boolean => {
    if (payload.length >= 6 && payload.subarray(0, 6).toString('binary') === 'Exif\0\0') return true;
    const head = payload.subarray(0, 64).toString('binary');
    return head.includes('http://ns.adobe.com/xap/') || head.includes('http://ns.adobe');
  };
  while (pos + 4 <= buf.length) {
    if (buf[pos] !== 0xff) break;
    const marker = buf[pos + 1];
    // Standalone markers (no length field).
    if (marker === 0xd8 || marker === 0xd9 || (marker >= 0xd0 && marker <= 0xd7) || marker === 0x01) {
      out.push(buf.subarray(pos, pos + 2));
      pos += 2;
      if (marker === 0xd9) break;
      continue;
    }
    if (pos + 4 > buf.length) break;
    const segLen = buf.readUInt16BE(pos + 2);
    if (segLen < 2 || pos + 2 + segLen > buf.length) break;
    const segment = buf.subarray(pos, pos + 2 + segLen);
    const payload = buf.subarray(pos + 4, pos + 2 + segLen);
    const isApp1 = marker === 0xe1;
    const isApp13 = marker === 0xed;
    if ((isApp1 && isExifApp1(payload)) || isApp13) {
      // APP1: drop Exif/XMP only (both share the APP1 marker and are PII
      // carriers). Non-Exif APP1 segments are preserved. APP13: Photoshop
      // IRB (captions/authors). ICC (APP2) kept.
      strippedBytes += segment.length;
      pos += 2 + segLen;
      continue;
    }
    out.push(segment);
    pos += 2 + segLen;
    // Start-of-scan: remainder is entropy-coded image data — copy verbatim.
    if (marker === 0xda) {
      out.push(buf.subarray(pos));
      break;
    }
  }
  if (strippedBytes === 0) return { buf, strippedBytes: 0 };
  return { buf: Buffer.concat(out), strippedBytes };
}

const PNG_TEXT_KEYWORDS = new Set([
  'author',
  'creator',
  'description',
  'comment',
  'software',
  'title',
  'copyright',
  'creation time',
  'disclaimer',
  'warning',
  'source',
  'artist',
  // Adobe XMP carriers (matched case-insensitively via toLowerCase lookup):
  // iTXt keyword 'XML:com.adobe.xmp' (Photoshop) and bare 'xmp'.
  'xml:com.adobe.xmp',
  'xmp',
]);

/**
 * Strips PNG textual PII chunks (tEXt/zTXt/iTXt) whose keyword is an
 * authorship/description carrier, plus the binary eXIf chunk (PNG spec v1.5.0
 * EXIF/GPS carrier from cameras/phones). IHDR/PLTE/IDAT/IEND and color chunks
 * (gAMA/cHRM/sRGB/iCCP) are preserved. Returns original when not a PNG.
 * Keyword match is case-insensitive (lowercased lookup).
 */
export function stripPngTextChunks(buf: Buffer): { buf: Buffer; strippedBytes: number } {
  const PNG_SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  if (buf.length < 8 || !buf.subarray(0, 8).equals(PNG_SIG)) return { buf, strippedBytes: 0 };
  const out: Buffer[] = [buf.subarray(0, 8)];
  let strippedBytes = 0;
  let pos = 8;
  while (pos + 8 <= buf.length) {
    const len = buf.readUInt32BE(pos);
    const type = buf.subarray(pos + 4, pos + 8).toString('ascii');
    const total = 12 + len;
    if (pos + total > buf.length) break;
    const chunk = buf.subarray(pos, pos + total);
    // eXIf: binary EXIF/GPS — strip unconditionally (always a PII carrier).
    if (type === 'eXIf') {
      strippedBytes += chunk.length;
      pos += total;
      continue;
    }
    if (type === 'tEXt' || type === 'zTXt' || type === 'iTXt') {
      const nul = chunk.indexOf(0x00, 8);
      const keyword =
        nul > 8 ? chunk.subarray(8, nul).toString('latin1').trim().toLowerCase() : '';
      if (PNG_TEXT_KEYWORDS.has(keyword)) {
        strippedBytes += chunk.length;
        pos += total;
        continue;
      }
    }
    out.push(chunk);
    pos += total;
    if (type === 'IEND') break;
  }
  if (strippedBytes === 0) return { buf, strippedBytes: 0 };
  // Copy any trailing bytes verbatim (defensive; well-formed PNGs end at IEND).
  if (pos < buf.length) out.push(buf.subarray(pos));
  return { buf: Buffer.concat(out), strippedBytes };
}

export function stripImageExif(buf: Buffer): { buf: Buffer; strippedBytes: number } {
  // By what the file is: a photograph named .png is still a photograph.
  if (buf[0] === 0xff && buf[1] === 0xd8) return stripJpegExif(buf);
  if (buf[0] === 0x89 && buf[1] === 0x50) return stripPngTextChunks(buf);
  if (buf.subarray(0, 4).toString('latin1') === 'GIF8') return stripGifComments(buf);
  if (buf.subarray(0, 4).toString('latin1') === 'RIFF' && buf.subarray(8, 12).toString('latin1') === 'WEBP') return stripWebpMetadata(buf);
  return { buf, strippedBytes: 0 };
}

/** A GIF without its comment blocks and application data; the block that says how often an animation repeats stays. */
function stripGifComments(buf: Buffer): { buf: Buffer; strippedBytes: number } {
  const none = { buf, strippedBytes: 0 };
  if (buf.length < 13) return none;
  const table = (flags: number) => (flags & 0x80 ? 3 * (1 << ((flags & 7) + 1)) : 0);
  let pos = 13 + table(buf[10]!);
  const kept = [buf.subarray(0, pos)];
  /** Past the data sub-blocks that start at `at`; -1 when the file ends inside them. */
  const past = (at: number): number => {
    while (at < buf.length && buf[at] !== 0) at += buf[at]! + 1;
    return at < buf.length ? at + 1 : -1;
  };
  let strippedBytes = 0;
  while (pos < buf.length && buf[pos] !== 0x3b) {
    const start = pos;
    let drop = false;
    if (buf[pos] === 0x21) {
      const label = buf[pos + 1];
      drop = label === 0xfe || (label === 0xff && !/^(?:NETSCAPE|ANIMEXTS)/.test(buf.subarray(pos + 3, pos + 11).toString('latin1')));
      pos = past(pos + 2);
    } else if (buf[pos] === 0x2c && pos + 10 < buf.length) {
      pos = past(pos + 10 + table(buf[pos + 9]!) + 1);
    } else return none;
    if (pos < 0) return none;
    if (drop) strippedBytes += pos - start;
    else kept.push(buf.subarray(start, pos));
  }
  if (strippedBytes === 0) return none;
  return { buf: Buffer.concat([...kept, buf.subarray(pos)]), strippedBytes };
}

/** A WebP picture without its EXIF and XMP chunks. */
function stripWebpMetadata(buf: Buffer): { buf: Buffer; strippedBytes: number } {
  const kept = [Buffer.from(buf.subarray(0, 12))];
  let strippedBytes = 0;
  for (let pos = 12; pos + 8 <= buf.length; ) {
    const size = buf.readUInt32LE(pos + 4);
    const total = 8 + size + (size % 2);
    const chunk = Buffer.from(buf.subarray(pos, pos + total));
    const name = chunk.subarray(0, 4).toString('latin1');
    if (name === 'EXIF' || name === 'XMP ') strippedBytes += chunk.length;
    else {
      // The header says which chunks follow.
      if (name === 'VP8X' && chunk.length > 8) chunk[8]! &= ~0x0c;
      kept.push(chunk);
    }
    pos += total;
  }
  if (strippedBytes === 0) return { buf, strippedBytes: 0 };
  const out = Buffer.concat(kept);
  out.writeUInt32LE(out.length - 8, 4);
  return { buf: out, strippedBytes };
}

/**
 * Redacts contact identifiers inside an embedded SpreadsheetML workbook
 * (`word/embeddings/*.xlsx`, itself a zip). Every inner XML-ish entry is
 * gated for forbidden markup (fail-closed) then scanned for element-text and
 * attribute PII with the shared patterns; opaque inner blobs pass through
 * untouched. Returns the input buffer verbatim when nothing redacts, so
 * clean workbooks stay byte-identical. Non-zip payloads pass through
 * untouched (opaque bins stay opaque).
 */
export function sanitizeEmbeddedWorkbookBytes(
  buf: Buffer,
  outerName: string,
  options?: SanitizeOptions
): { buf: Buffer; purgedPII: number } {
  const o = resolveOptions(options);
  const none = { buf, purgedPII: 0 };
  if (!buf || buf.length < 4) return none;
  let inner: AdmZip;
  try {
    inner = new AdmZip(buf);
  } catch {
    return none;
  }
  let entries: ReturnType<AdmZip['getEntries']>;
  try {
    entries = inner.getEntries();
  } catch {
    return none;
  }
  if (!Array.isArray(entries) || entries.length === 0) return none;
  // The workbook is a zip inside the package: apply the same size and ratio ceilings as the outer file before any
  // entry is inflated. Over a ceiling the run fails (E_LIMIT) rather than passing the workbook through unread.
  checkZipBombCeilings(inner, { sourceCompressedBytes: buf.length });
  let purgedPII = 0;
  let changed = false;
  for (const entry of entries) {
    if (!entry || entry.isDirectory) continue;
    const innerName = entry.entryName;
    // Only XML entries are read; a binary entry is not inflated at all.
    if (!isXmlPart(innerName)) continue;
    let data: Buffer;
    try {
      data = Buffer.from(entry.getData());
    } catch {
      continue;
    }
    const utf8 = asUtf8XmlPart(data);
    const xml = utf8.toString('utf8');
    assertNoForbiddenMarkup(xml, `${outerName}!${innerName}`);
    let next = xml;
    // The workbook's own properties name who made it: metadata, as the document's are.
    if (o.purgeAuthors && innerName === 'docProps/core.xml') next = sanitizeCorePropertiesXml(next, o).xml;
    else if (o.purgeAuthors && innerName === 'docProps/app.xml') next = sanitizeAppPropertiesXml(next, o).xml;
    else if (o.purgeAuthors && innerName === 'docProps/custom.xml') next = sanitizeCustomPropertiesXml(next, o).xml;
    // The cells are what the chart shows: changed only when the visible text is to be redacted.
    if (o.purgeBodyPII) {
      const textRes = redactTextNodePii(next, true);
      const attrRes = redactAttributePii(textRes.xml, true);
      purgedPII += textRes.count + attrRes.count;
      next = attrRes.xml;
    }
    if (next !== xml || utf8 !== data) {
      changed = true;
      inner.updateFile(innerName, Buffer.from(next, 'utf8'));
    }
  }
  if (o.purgeAuthors || o.purgeExif || o.purgeBodyPII) {
    for (const entry of inner.getEntries().filter((e) => /^docProps\/thumbnail\.[^/]+$/i.test(e.entryName))) {
      inner.deleteFile(entry.entryName);
      changed = true;
    }
  }
  if (!changed) return { buf, purgedPII };
  clampZipEntryTimes(inner);
  return { buf: inner.toBuffer(), purgedPII };
}

const XML_PART_RE =
  /^(word\/document\.xml|word\/styles\.xml|word\/stylesWithEffects\.xml|word\/numbering\.xml|word\/comments\.xml|word\/commentsExtended\.xml|word\/footnotes\.xml|word\/endnotes\.xml|word\/settings\.xml|word\/header.*\.xml|word\/footer.*\.xml|word\/people\.xml|word\/glossary\/.*\.xml|word\/customXml\/.*\.xml|word\/charts\/.*\.xml|word\/embeddings\/.*\.xml|customXml\/.*\.xml)$/i;

/** A read/write view of a package map, so the comment helpers that work on a parser's zip can work on it. */
function bufferZipAdapter(files: Map<string, Buffer>, touched?: Set<string>): DocxZipAdapter {
  const write = (path: string, content: Buffer): void => {
    files.set(path, content);
    touched?.add(path);
  };
  return {
    hasFile: path => files.has(path),
    readText: path => {
      const data = files.get(path);
      if (!data) throw new Error(`E_VALIDATION: Part ${path} was not found.`);
      return data.toString('utf8');
    },
    readTextOrNull: path => files.get(path)?.toString('utf8') ?? null,
    writeText: (path, content) => write(path, Buffer.from(content, 'utf8')),
    writeBuffer: (path, content) => write(path, Buffer.from(content)),
  };
}

/**
 * Deletes the comment threads that hold any of `ids` from the comment parts of `files`, and drops the
 * whole comment family (parts, relationships, content types) when no comment is left. Returns how many
 * comments were deleted. A thread is deleted whole, with its replies and its extended data.
 */
function deleteRemovedComments(files: Map<string, Buffer>, ids: ReadonlySet<number>, touched: Set<string>): number {
  const zip = bufferZipAdapter(files, touched);
  // The anchors went with the removed paragraphs, so the thread is deleted from the comment parts only.
  const noMarkup = new DOMParser().parseFromString('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>', 'text/xml');
  let deleted = 0;
  for (const [root, members] of commentThreadMap(zip)) {
    if (!members.some(member => ids.has(member))) continue;
    deleteCommentThread(zip, noMarkup, root);
    deleted += members.length;
  }
  if (/<w:comment[\s>]/.test(files.get('word/comments.xml')?.toString('utf8') ?? '')) return deleted;
  // The last comment is gone: the family goes with it, as Word does.
  const dropped = new Set(COMMENT_PART_NAMES.filter(name => files.has(name)));
  for (const name of dropped) {
    files.delete(name);
    touched.add(name);
    const relsName = `word/_rels/${name.split('/').pop()}.rels`;
    if (files.has(relsName)) { files.delete(relsName); touched.add(relsName); }
  }
  for (const [name, data] of [...files]) {
    if (name === '[Content_Types].xml') {
      const r = stripCommentContentTypes(data.toString('utf8'), dropped);
      if (r.removed) { files.set(name, Buffer.from(r.xml, 'utf8')); touched.add(name); }
    } else if (name.endsWith('.rels')) {
      const r = stripCommentRelationships(data.toString('utf8'), dropped, name);
      if (r.removed) { files.set(name, Buffer.from(r.xml, 'utf8')); touched.add(name); }
    }
  }
  return deleted;
}

/**
 * Sanitizes an in-memory package map (entry path -> bytes). Word XML parts
 * (document/styles/stylesWithEffects/numbering/comments/commentsExtended/footnotes/endnotes/
 * settings/headers/footers/people/customXml/charts/embeddings XML) are purged of
 * RSIDs/authors, embedded workbook packages (`word/embeddings/*.xlsx`) have
 * their inner sheet text scanned for contact identifiers, core/app/custom
 * props of authors/PII, images of EXIF.
 * With `acceptAllRevisions`, tracked deletions/moves are dropped, insertions/
 * move-destinations unwrapped, cell markers resolved, and `*PrChange`
 * wrappers dropped in every word part; with `stripComments`, the comment parts
 * are deleted (adjuncts gated on `word/comments.xml` presence, orphans incl.)
 * and their content-type / relationship / reference traces removed.
 * The input map is never mutated; a fresh map is returned with the report.
 */
export function sanitizePackageEntries(
  files: Map<string, Buffer>,
  opts?: SanitizeOptions
): { files: Map<string, Buffer>; report: SanitizeReport } {
  const o = resolveOptions(opts);
  // The scrubbing below reads parts by the usual prefixes. A part that binds a table namespace to another prefix is
  // rewritten first, in a staging copy; if any part cannot be rewritten safely the whole run is refused.
  try {
    files = canonicaliseBufferMap(files, (name) => isDroppedEntry(name)).files;
  } catch (err) {
    if (err instanceof PrefixRefusal) throw new Error(err.message);
    throw err;
  }
  // Macro/active-content gate runs FIRST (fail-closed before any other
  // work): default refuses naming the parts, allow preserves them verbatim,
  // strip removes them with per-entry accounting below.
  let current = files;
  let macroParts: string[] = [];
  let strippedMacros: string[] = [];
  const macroTouched: string[] = [];
  {
    const readText = (name: string): string | null => {
      const buf = current.get(name);
      return buf ? buf.toString('utf8') : null;
    };
    macroParts = findMacroPartNames(current.keys(), readText);
    if (macroParts.length > 0) {
      if (o.allowMacros) {
        // Preserve: bins and macro rels flow through the verbatim branches
        // below untouched (byte-identical).
      } else if (o.stripMacros) {
        const working = new Map(current);
        const stripped = applyMacroStrip(mapMacroStore(working));
        current = working;
        strippedMacros = stripped.removed;
        macroTouched.push(...stripped.removed, ...stripped.edited);
      } else {
        throw macroRefusalError(macroParts, 'sanitize');
      }
    }
  }

  // Ingress XXE and rogue entry checks
  const out = new Map<string, Buffer>();
  const touched = new Set<string>();
  let removedRSIDs = 0;
  let purgedAuthors = 0;
  let strippedExifBytes = 0;
  let propsPII = 0;
  let bodyPII = 0;
  let acceptedRevisions = 0;
  const unresolvedRevisions: UnresolvedRevision[] = [];
  const revisionByKind: Record<string, number> = {};
  let strippedComments = 0;
  const strippedSvg: string[] = [];
  const droppedRogue: string[] = [];
  // Per-part scan evidence (see SanitizeReport.scannedParts): every entry
  // that passes through a content scan below is recorded, whether or not
  // anything was purged, so all-zero purge counts stay trustworthy.
  const scanned = new Set<string>();
  for (const n of macroTouched) touched.add(n);
  const noteDropped = (name: string): void => {
    if (!droppedRogue.includes(name)) {
      droppedRogue.push(name);
      touched.add(name);
    }
  };
  for (const [name, data] of current) {
    if (isDroppedEntry(name)) {
      noteDropped(name);
      continue;
    }
    if (isXmlPart(name)) {
      assertNoForbiddenMarkup(data.toString('utf8'), name);
    }
  }

  // D-2: drop comment parts before the per-part pass so their bodies
  // (author names, privileged text) leave the package entirely.
  // Choice (documented): adjuncts (commentsExtended/people) drop only when
  // word/comments.xml is present. Standalone people.xml from external Word
  // co-authoring without comments is preserved (not a comment adjunct in that
  // shape) to avoid over-deletion; kept adjuncts still get RSID/author
  // purging via the shared XML pass. Orphan word/_rels/<part>.rels for each
  // dropped part is removed too (no dangling part left behind).
  const droppedCommentParts = new Set<string>();
  const droppedOrphanRels = new Set<string>();
  if (o.stripComments) {
    const hasComments = current.has('word/comments.xml');
    for (const name of COMMENT_PART_NAMES) {
      if (!current.has(name)) continue;
      if (name !== 'word/comments.xml' && !hasComments) {
        continue;
      }
      droppedCommentParts.add(name);
      touched.add(name);
    }
    for (const name of droppedCommentParts) {
      const base = name.split('/').pop();
      if (!base) continue;
      const relsName = `word/_rels/${base}.rels`;
      if (current.has(relsName)) {
        droppedOrphanRels.add(relsName);
        touched.add(relsName);
      }
    }
    strippedComments += droppedCommentParts.size + droppedOrphanRels.size;
  }

  // Accepting revisions removes paragraphs; the comments anchored in them go too (as Word does), so
  // their text, authors and dates do not outlive the text they were written about. The resolver asks
  // first (commentsOk): a thread that is also anchored outside the removed text keeps the paragraph.
  const removedCommentIds = new Set<number>();
  const shown = boundDataParts(current);
  const commentHooks: RevisionCommentHooks | undefined =
    o.acceptAllRevisions && !o.stripComments && current.has('word/comments.xml')
      ? (() => {
          const threads = commentThreadMap(bufferZipAdapter(current));
          return { commentsOk: (ids: number[]) => commentThreadsCoveredBy(threads, ids) };
        })()
      : undefined;

  for (const [name, data] of current) {
    if (droppedCommentParts.has(name) || droppedOrphanRels.has(name)) continue;
    if (isDroppedEntry(name)) {
      noteDropped(name);
      continue;
    }
    if (XML_PART_RE.test(name)) {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = sanitizeDocumentXml(xml, o, name, { ...commentHooks, shown });
      for (const id of r.removedComments ?? []) removedCommentIds.add(id);
      removedRSIDs += r.removedRSIDs;
      purgedAuthors += r.purgedAuthors;
      acceptedRevisions += r.acceptedRevisions;
      unresolvedRevisions.push(...r.unresolvedRevisions);
      for (const [kind, count] of Object.entries(r.revisionByKind)) revisionByKind[kind] = (revisionByKind[kind] ?? 0) + count;
      strippedComments += r.strippedCommentRefs;
      bodyPII += r.bodyPII;
      propsPII += r.peoplePII;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name === '[Content_Types].xml' && droppedCommentParts.size > 0) {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = stripCommentContentTypes(xml, droppedCommentParts);
      strippedComments += r.removed;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name.endsWith('.rels') && droppedCommentParts.size > 0) {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = stripCommentRelationships(xml, droppedCommentParts, name);
      strippedComments += r.removed;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name === 'docProps/core.xml') {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = sanitizeCorePropertiesXml(xml, o);
      purgedAuthors += r.purgedAuthors;
      propsPII += r.purgedPII;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name === 'docProps/app.xml') {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = sanitizeAppPropertiesXml(xml, o);
      purgedAuthors += r.purgedAuthors;
      propsPII += r.purgedPII;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name === 'docProps/custom.xml') {
      scanned.add(name);
      const xml = data.toString('utf8');
      const r = sanitizeCustomPropertiesXml(xml, o);
      purgedAuthors += r.purgedAuthors;
      propsPII += r.purgedPII;
      if (r.xml !== xml) touched.add(name);
      out.set(name, Buffer.from(r.xml, 'utf8'));
    } else if (name === 'word/_rels/settings.xml.rels' && o.purgeAuthors) {
      const xml = data.toString('utf8');
      const next = removeElements(xml, 'Relationship', (element) => /\bType\s*=\s*(["'])[^"']*\/attachedTemplate\1/.test(element)).xml;
      if (next !== xml) touched.add(name);
      out.set(name, Buffer.from(next, 'utf8'));
    } else if (isEmbeddingWorkbookPartName(name) && (o.purgeBodyPII || o.purgeAuthors)) {
      scanned.add(name);
      const r = sanitizeEmbeddedWorkbookBytes(Buffer.from(data), name, o);
      bodyPII += r.purgedPII;
      if (!r.buf.equals(Buffer.from(data))) touched.add(name);
      out.set(name, r.buf);
    } else if (name.startsWith('word/media/') && o.purgeExif) {
      scanned.add(name);
      if (/\.svg$/i.test(name)) {
        // D5 sanitize path (strip-loud): script-capable SVG constructs are
        // stripped (never refused here) and the part is named loudly below.
        // Untouched bytes flow through verbatim so clean SVGs stay
        // byte-identical (no UTF-8 round-trip when nothing stripped).
        const r = stripSvgActiveContent(data.toString('utf8'));
        if (r.removed.length > 0) {
          touched.add(name);
          strippedSvg.push(name);
          out.set(name, Buffer.from(r.cleaned, 'utf8'));
        } else {
          out.set(name, Buffer.from(data));
        }
      } else {
        const r = stripImageExif(Buffer.from(data));
        strippedExifBytes += r.strippedBytes;
        if (r.strippedBytes > 0) touched.add(name);
        out.set(name, r.buf);
      }
    } else {
      // M4: word/embeddings/*.xlsm|*.xlsb|*.bin never reach this passthrough
      // under the default disposition — the macro gate above refuses them
      // (E_VALIDATION) unless --allow-macros preserves them verbatim or
      // --strip-macros removes them. Only macro-free parts flow here.
      out.set(name, Buffer.from(data));
    }
  }

  if (removedCommentIds.size > 0 && out.has('word/comments.xml')) {
    strippedComments += deleteRemovedComments(out, removedCommentIds, touched);
  }

  // After tracked changes and comments, so that what they took with them is not counted again.
  const removedHiddenText = o.removeHiddenText ? removeHidden(out, touched) : 0;
  if (o.removeHiddenText && countHidden(out) > 0) throw new Error('E_VALIDATION: sanitize could not finish "hiddenText": hidden text is left. Nothing was written. Open the file in Word, save it again, then retry.');
  if (o.purgeBodyPII) bodyPII += scrubPiiLinks(out, touched, scanned);
  unbindProperties(out, touched, touched);
  if (o.purgeAuthors || o.purgeExif || o.purgeBodyPII) dropThumbnails(out, touched);
  if (o.purgeAuthors) removeLeftovers(out, touched, shown);

  assertSanitizePostconditions(out, o, unresolvedRevisions);
  // What a reader would call a comment: the definitions that are gone, not the parts, markers and list entries that went with them.
  strippedComments = Math.max(0, countComments(files) - countComments(out));

  return {
    files: out,
    report: {
      ok: true,
      zeroRetention: o.zeroRetention,
      removedRSIDs,
      purgedAuthors,
      strippedExifBytes,
      purgedPII: propsPII + bodyPII,
      bodyPII,
      propsPII,
      acceptedRevisions,
      unresolvedRevisions,
      revisionByKind,
      strippedComments,
      removedHiddenText,
      filesTouched: [...touched].sort(),
      droppedRogue: [...droppedRogue].sort(),
      scannedParts: [...scanned].sort(),
      scannedCount: scanned.size,
      macroParts: [...macroParts].sort(),
      strippedMacros: [...strippedMacros].sort(),
      stillHolds: stillHolds(out),
      strippedSvgActive: [...strippedSvg].sort(),
    },
  };
}

/** Link schemes whose target is a person's address or number. */
const PII_LINK_SCHEME = /^\s*(?:mailto|tel|sms|callto|fax):/i;
/** DrawingML link elements: they hold nothing but the link, so they go with it. */
const DRAWING_LINK_NAMES = new Set(['hlinkClick', 'hlinkHover', 'hlinkMouseOver']);
/** What a link that is kept but whose target held personal data points at. */
const REDACTED_LINK_TARGET = 'https://redacted.invalid/';

/** True when an external link target holds personal data: a mail, phone or fax link, or an address or SSN inside a web link. */
function linkTargetHasPii(target: string): boolean {
  if (PII_LINK_SCHEME.test(target)) return true;
  let decoded = target;
  try {
    decoded = decodeURIComponent(target);
  } catch {
    // A target that is not percent-encoded correctly is read as written.
  }
  return new RegExp(EMAIL_RE.source).test(decoded) || new RegExp(SSN_RE.source).test(decoded);
}

/**
 * A link's address lives in its part's relationships (`word/_rels/document.xml.rels`), not in the text, so the text
 * pass never sees it. Every external relationship whose target holds personal data is removed: a `w:hyperlink` on it
 * is unwrapped (its runs stay, with their already redacted text) and a DrawingML link element is dropped. A
 * relationship that something else refers to is kept with its target replaced, so no reference dangles. Returns how
 * many targets were scrubbed.
 */
function scrubPiiLinks(out: Map<string, Buffer>, touched: Set<string>, scanned: Set<string>): number {
  let count = 0;
  for (const [relsName, data] of [...out]) {
    if (!/(?:^|\/)_rels\/[^/]+\.rels$/i.test(relsName)) continue;
    scanned.add(relsName);
    const relsXml = splitXmlProlog(data.toString('utf8'));
    const relsDoc = parseFailClosedXml(relsXml.body, relsName);
    const flagged = new Map<string, Element>();
    for (const rel of Array.from(relsDoc.getElementsByTagNameNS(REL_NS, 'Relationship'))) {
      const id = rel.getAttribute('Id');
      if (id && rel.getAttribute('TargetMode') === 'External' && linkTargetHasPii(rel.getAttribute('Target') ?? '')) flagged.set(id, rel);
    }
    if (flagged.size === 0) continue;
    const owner = relsOwnerPart(relsName);
    const ownerData = owner ? out.get(owner) : undefined;
    // Ids that something other than a link element refers to: their relationship stays, with a neutral target.
    const keep = new Set<string>();
    if (owner && ownerData && /\.xml$/i.test(owner)) {
      const ownerXml = splitXmlProlog(ownerData.toString('utf8'));
      const ownerDoc = parseFailClosedXml(ownerXml.body, owner);
      const unwrap: Element[] = [];
      const drop: Element[] = [];
      const all = ownerDoc.getElementsByTagName('*');
      for (let i = 0; i < all.length; i++) {
        const el = all[i];
        for (let a = 0; a < el.attributes.length; a++) {
          const attr = el.attributes[a];
          if (attr.namespaceURI !== DOC_REL_NS || !flagged.has(attr.value)) continue;
          if (el.namespaceURI === W_NS && el.localName === 'hyperlink') unwrap.push(el);
          else if (DRAWING_LINK_NAMES.has(el.localName ?? '')) drop.push(el);
          else keep.add(attr.value);
        }
      }
      for (const el of unwrap) {
        const parent = el.parentNode;
        if (!parent) continue;
        while (el.firstChild) parent.insertBefore(el.firstChild, el);
        parent.removeChild(el);
      }
      for (const el of drop) el.parentNode?.removeChild(el);
      if (unwrap.length + drop.length > 0) {
        out.set(owner, Buffer.from(serializeWithProlog(ownerXml.head, ownerDoc), 'utf8'));
        touched.add(owner);
      }
    }
    for (const [id, rel] of flagged) {
      if (keep.has(id)) rel.setAttribute('Target', REDACTED_LINK_TARGET);
      else rel.parentNode?.removeChild(rel);
      count += 1;
    }
    out.set(relsName, Buffer.from(serializeWithProlog(relsXml.head, relsDoc), 'utf8'));
    touched.add(relsName);
  }
  return count;
}

/**
 * A scrub that reports success must have done what its option says. After the per-part pass the output is checked
 * by the usual prefixes (the ingress at the top of the run guarantees them): a leftover is a failure of the whole
 * run, never a quiet success. Covers body, headers, footers, notes, comments and extension parts alike, because it
 * looks at every XML part in the output.
 */
function assertSanitizePostconditions(out: Map<string, Buffer>, o: Required<Pick<SanitizeOptions, 'purgeRSIDs' | 'purgeAuthors' | 'acceptAllRevisions' | 'stripComments'>> & { replacementAuthor: string }, unresolved: readonly UnresolvedRevision[]): void {
  const fail = (option: string, part: string, what: string): never => {
    throw new Error(`E_VALIDATION: sanitize could not finish "${option}": ${part} still has ${what}. Nothing was written. Open the file in Word, save it again, then retry.`);
  };
  const authorAttr = /\s(?:w|w15):author\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (const [name, data] of out) {
    if (!name.toLowerCase().endsWith('.xml') || !name.startsWith('word/')) continue;
    // Comments, CDATA sections and processing instructions can hold example markup; it is not an attribute.
    const xml = data.toString('utf8').replace(OPAQUE_RE, '');
    if (o.purgeRSIDs) {
      RSID_ATTR_RE.lastIndex = 0;
      if (RSID_ATTR_RE.test(xml)) fail('purgeRSIDs', name, 'revision-save ids (w:rsid*)');
      RSID_ELEM_RE.lastIndex = 0;
      if (RSID_ELEM_RE.test(xml)) fail('purgeRSIDs', name, 'the rsid list');
    }
    if (o.purgeAuthors) {
      authorAttr.lastIndex = 0;
      for (let m = authorAttr.exec(xml); m !== null; m = authorAttr.exec(xml)) {
        if (decodeXmlEntities(m[1] ?? m[2] ?? '') !== o.replacementAuthor) fail('purgeAuthors', name, 'an author name');
      }
    }
    if (o.acceptAllRevisions) assertOnlyReportedRevisions(name, xml, unresolved);
    if (o.stripComments && /<w:comment(RangeStart|RangeEnd|Reference)[\s/>]/.test(xml)) {
      fail('stripComments', name, 'comment anchors');
    }
  }
  if (o.stripComments && out.has('word/comments.xml')) fail('stripComments', 'word/comments.xml', 'the comments part');
}

/**
 * Removes personal and hidden data from a .docx file and returns the new bytes with a report. The options choose what to remove: author names, revision ids, image metadata,
 * personal data such as email addresses, comments and tracked changes. The report holds counts and part names only, never the values that were removed.
 */
export function scrubDocxBuffer(
  docx: Buffer,
  opts?: SanitizeOptions
): { buffer: Buffer; report: SanitizeReport } {
  const o = resolveOptions(opts);
  const zip = new AdmZip(docx);
  checkZipBombCeilings(zip, { sourceCompressedBytes: docx.length });

  const files = new Map<string, Buffer>();
  const preDropped: string[] = [];
  for (const entry of zip.getEntries()) {
    if (entry.isDirectory) continue;
    if (isDroppedEntry(entry.entryName)) {
      if (!preDropped.includes(entry.entryName)) preDropped.push(entry.entryName);
      continue;
    }
    let data: Buffer = Buffer.from(entry.getData());
    if (isXmlPart(entry.entryName)) {
      // Every pass below reads and writes UTF-8: a part left in UTF-16 would be damaged, and what it holds would stay.
      data = asUtf8XmlPart(data);
      assertNoForbiddenMarkup(data.toString('utf8'), entry.entryName);
    }
    files.set(entry.entryName, data);
  }
  const { files: clean, report } = sanitizePackageEntries(files, o);
  for (const name of preDropped) {
    if (!report.droppedRogue.includes(name)) report.droppedRogue.push(name);
    if (!report.filesTouched.includes(name)) report.filesTouched.push(name);
  }
  report.droppedRogue.sort();
  report.filesTouched.sort();
  const next = new AdmZip();
  for (const [name, data] of clean) next.addFile(name, data);
  clampZipEntryTimes(next);
  return { buffer: next.toBuffer(), report };
}

/**
 * Non-throwing macro scan over a raw DOCX buffer (zip names + rel contents).
 * Used by read-only gates (e.g. PDF export) that never build a parser.
 */
export function listMacroPartsInBuffer(docx: Buffer): string[] {
  const zip = new AdmZip(docx);
  const names: string[] = [];
  for (const entry of zip.getEntries()) {
    if (!entry.isDirectory) names.push(entry.entryName);
  }
  return findMacroPartNames(names, (n) => {
    try {
      const e = zip.getEntry(n);
      return e ? e.getData().toString('utf8') : null;
    } catch {
      return null;
    }
  });
}

/**
 * Strips macro parts from a raw DOCX buffer (explicit-strip entry point for
 * flows that never build a parser). Call only after an explicit strip choice;
 * returns the re-packed buffer plus removed/edited entry names.
 */
export function stripMacroPartsFromBuffer(docx: Buffer): {
  buffer: Buffer;
  removed: string[];
  edited: string[];
} {
  const zip = new AdmZip(docx);
  checkZipBombCeilings(zip, { sourceCompressedBytes: docx.length });
  const files = new Map<string, Buffer>();
  for (const entry of zip.getEntries()) {
    if (entry.isDirectory) continue;
    files.set(entry.entryName, Buffer.from(entry.getData()));
  }
  const { removed, edited } = applyMacroStrip(mapMacroStore(files));
  const next = new AdmZip();
  for (const [name, data] of files) next.addFile(name, data);
  clampZipEntryTimes(next);
  return { buffer: next.toBuffer(), removed, edited };
}

/** The comments of a package: the definitions in `word/comments.xml`. */
function countComments(files: ReadonlyMap<string, Buffer>): number {
  return files.get('word/comments.xml')?.toString('utf8').replace(/<!--[\s\S]*?-->/g, '').match(/<w:comment[\s/>]/g)?.length ?? 0;
}

/**
 * What a person or program chooses when it sanitizes a document. Names, ids, metadata and picture data are always removed.
 * The text a reader sees changes only with `redactPii`. Tracked changes, comments and macros are removed or kept only as said here.
 */
export const SanitizeChoicesSchema = z.strictObject({
  /** `recipient`: a copy to send outside. Tracked changes are accepted, comments and macros removed. A choice given beside it wins. */
  profile: z.enum(['recipient']).optional(),
  revisions: z.enum(['accept', 'keep']).optional(),
  comments: z.enum(['remove', 'keep']).optional(),
  macros: z.enum(['strip', 'keep']).optional(),
  /** Text that Word does not show (the Hidden font setting, hidden table rows). */
  hiddenText: z.enum(['remove', 'keep']).optional(),
  /** Also replace email addresses, phone numbers, US Social Security numbers and card numbers in the text with `[redacted]`. */
  redactPii: z.boolean().optional(),
  replacementAuthor: z.string().max(256).optional(),
  /** Default true: title, subject, keywords, description, category and dates are removed and authorship is left empty. `false` keeps those properties. */
  zeroRetention: z.boolean().optional(),
});
export type SanitizeChoices = z.infer<typeof SanitizeChoicesSchema>;

/** The tracked changes, comments and macro parts a document holds: what a choice is needed for. */
export interface ReviewContent {
  revisions: number;
  comments: number;
  macroParts: string[];
  /** Pieces of hidden text, and hidden table rows. */
  hiddenText: number;
}

/** What a run kept, and whether it changed visible text. */
export interface SanitizeOutcome extends SanitizeReport {
  kept: ReviewContent;
  bodyTextRedacted: boolean;
  /** Set where the file is known: the history beside it (`.astra`) still holds earlier versions, with what was removed now. */
  historyRetained?: boolean;
}

/** `sanitize` was asked to choose for a document that has something to choose about. Nothing was changed. */
export class SanitizeChoiceError extends Error {
  readonly code = 'E_NEEDS_CHOICE';
  readonly remedy: string;
  readonly details: { found: ReviewContent; requiredOptions: string[] };

  constructor(found: ReviewContent, requiredOptions: string[]) {
    const has = [
      found.revisions > 0 ? `${found.revisions} tracked change mark${found.revisions === 1 ? '' : 's'}` : '',
      found.comments > 0 ? `${found.comments} comment${found.comments === 1 ? '' : 's'}` : '',
      found.hiddenText > 0 ? `hidden text in ${found.hiddenText} place${found.hiddenText === 1 ? '' : 's'}` : '',
      found.macroParts.length > 0 ? `${found.macroParts.length} macro or active-content part${found.macroParts.length === 1 ? '' : 's'} (${found.macroParts.join(', ')})` : '',
    ].filter((part) => part !== '');
    super(`The document holds ${has.join(', ')}. Say what to do with ${requiredOptions.join(' and ')}; nothing was changed.`);
    this.name = 'SanitizeChoiceError';
    const values: Record<string, string> = { revisions: 'revisions "accept" or "keep"', comments: 'comments "remove" or "keep"', macros: 'macros "strip" or "keep"', hiddenText: 'hiddenText "remove" or "keep"' };
    this.remedy = `Choose ${requiredOptions.map((o) => values[o] ?? o).join(', ')}, or profile "recipient" to accept tracked changes and remove comments, macros and hidden text.`;
    this.details = { found, requiredOptions };
  }
}

const REVISION_MARK_RE = /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|[A-Za-z0-9]+Change)[\s/>]/g;

function reviewContentOf(files: ReadonlyMap<string, Buffer>): ReviewContent {
  let parts: ReadonlyMap<string, Buffer>;
  try {
    parts = canonicaliseBufferMap(new Map(files), (name) => isDroppedEntry(name)).files;
  } catch (err) {
    if (err instanceof PrefixRefusal) throw new Error(err.message);
    throw err;
  }
  let revisions = 0;
  for (const [name, data] of parts) {
    if (!name.startsWith('word/') || !name.endsWith('.xml')) continue;
    revisions += data.toString('utf8').replace(/<!--[\s\S]*?-->/g, '').match(REVISION_MARK_RE)?.length ?? 0;
  }
  const macroParts = findMacroPartNames(parts.keys(), (name) => parts.get(name)?.toString('utf8') ?? null).sort();
  return { revisions, comments: countComments(parts), macroParts, hiddenText: countHidden(parts) };
}

/** What `sanitizeDocxBuffer` would have to be told about this document. */
export function findReviewContent(docx: Buffer): ReviewContent {
  const zip = new AdmZip(docx);
  checkZipBombCeilings(zip, { sourceCompressedBytes: docx.length });
  const files = new Map<string, Buffer>();
  for (const entry of zip.getEntries()) {
    if (entry.isDirectory || isDroppedEntry(entry.entryName)) continue;
    const data = Buffer.from(entry.getData());
    files.set(entry.entryName, isXmlPart(entry.entryName) ? asUtf8XmlPart(data) : data);
  }
  return reviewContentOf(files);
}

/**
 * `sanitize` as every way in offers it (command line, tools, TypeScript and Python): removes what a document carries without showing,
 * and removes tracked changes, comments or macros only when told to. A document that holds some, with no choice made, is refused with
 * `SanitizeChoiceError`, which lists all of them at once. A document with none needs no choice.
 */
export function sanitizeDocxBuffer(docx: Buffer, choices?: SanitizeChoices): { buffer: Buffer; report: SanitizeOutcome } {
  const parsed = SanitizeChoicesSchema.safeParse(choices ?? {});
  if (!parsed.success) {
    const detail = parsed.error.issues.map((i) => `${i.path.join('.') || '(root)'}: ${i.message}`).join('; ');
    throw new Error(`E_VALIDATION: invalid sanitize options. ${detail}. Remedy: the options are ${Object.keys(SanitizeChoicesSchema.shape).join(', ')}.`);
  }
  const c = parsed.data;
  const recipient = c.profile === 'recipient';
  const revisions = c.revisions ?? (recipient ? 'accept' : undefined);
  const comments = c.comments ?? (recipient ? 'remove' : undefined);
  const macros = c.macros ?? (recipient ? 'strip' : undefined);
  const hiddenText = c.hiddenText ?? (recipient ? 'remove' : undefined);
  const found = findReviewContent(docx);
  const required = [
    ...(found.revisions > 0 && revisions === undefined ? ['revisions'] : []),
    ...(found.comments > 0 && comments === undefined ? ['comments'] : []),
    ...(found.macroParts.length > 0 && macros === undefined ? ['macros'] : []),
    ...(found.hiddenText > 0 && hiddenText === undefined ? ['hiddenText'] : []),
  ];
  if (required.length > 0) throw new SanitizeChoiceError(found, required);
  const { buffer, report } = scrubDocxBuffer(docx, {
    purgePII: true,
    purgeBodyPII: c.redactPii === true,
    acceptAllRevisions: revisions === 'accept',
    stripComments: comments === 'remove',
    removeHiddenText: hiddenText === 'remove',
    ...(macros === 'strip' ? { stripMacros: true } : macros === 'keep' ? { allowMacros: true } : {}),
    ...(c.replacementAuthor !== undefined ? { replacementAuthor: c.replacementAuthor } : {}),
    // Metadata is always removed (title, subject, keywords, dates, authorship). `zeroRetention: false` keeps the descriptive properties.
    zeroRetention: c.zeroRetention ?? true,
  });
  return { buffer, report: { ...report, kept: findReviewContent(buffer), bodyTextRedacted: report.bodyPII > 0 } };
}
