import * as fsp from 'fs/promises';
import * as path from 'path';
import { assertValidDocx, sanitizeDocxBuffer, SanitizeChoiceError, type SanitizeChoices, type SanitizeOutcome } from '@attentionform/astra-engine/internal';
import { AdmZip, getHistory, PII_COVERAGE, piiCoverageSentence, redactAttributePii, redactBodyPiiInWordText, redactTextNodePii } from '@attentionform/astra-engine/internal';
import { CLI_NAME, EXIT_OK, type GlobalOpts, print, printJson, printStderr } from './output';
import { failHuman, failWithCode } from './errors';
import { hasHelpFlag, printCommandHelp, usage } from './usage';
import { macroOutputRefusal, readDocx, writeDocx } from './io';

/**
 * The note that follows a sanitize summary. `pii=0` alone reads as "no personal data", but it only means that none of the patterns the check
 * knows was found, so the note names them, and says where they were looked for.
 */
function piiNote(report: { purgedPII: number; bodyPII: number }, bodyChecked: boolean): string {
  const counts = bodyChecked
    ? `pii=${report.purgedPII} counts every redaction; bodyRedactions=${report.bodyPII} counts those in the text and its links.`
    : `pii=${report.purgedPII} counts document properties only: the visible text was not checked or changed. Add --redact-pii to redact it.`;
  return `${CLI_NAME}: sanitize NOTE: ${piiCoverageSentence()} ${counts}`;
}

// Where --redact-pii found personal data is printed as locations (zip part and paragraph number), never as values.
export function isSanitizeBodyPartName(name: string): boolean {
  return (
    name === 'word/document.xml' || /^word\/(header|footer|footnotes|endnotes).*\.xml$/.test(name)
  );
}

export function isSanitizeCommentFamilyName(name: string): boolean {
  return (
    name === 'word/comments.xml' ||
    name === 'word/commentsExtended.xml' ||
    name === 'word/people.xml'
  );
}

export function isSanitizeStyleFamilyName(name: string): boolean {
  return name === 'word/styles.xml' || name === 'word/numbering.xml';
}

export function isSanitizeGenericTextName(name: string): boolean {
  return (
    /^word\/customXml\/.*\.xml$/.test(name) ||
    /^word\/charts\/.*\.xml$/.test(name) ||
    isSanitizeStyleFamilyName(name)
  );
}

/**
 * Structural locations of body PII that sanitize will redact (count-only,
 * never echoes values). One entry per redaction hit (`part#p<idx>` for
 * body/comment parts, `part#text` for generic text carriers). Bounded at
 * 1000 entries. Falls back to part-level markers when paragraph slicing
 * finds nothing but the whole-part count is non-zero, so a non-zero
 * bodyRedactions count never prints with an empty location list.
 */
export function collectBodyPiiLocations(inputBuf: Buffer): string[] {
  const locations: string[] = [];
  let zip: InstanceType<typeof AdmZip>;
  try {
    zip = new AdmZip(inputBuf);
  } catch {
    return [];
  }
  const pushCapped = (loc: string): void => {
    if (locations.length < 1000) locations.push(loc);
  };
  for (const entry of zip.getEntries()) {
    if (entry.isDirectory) continue;
    const name = entry.entryName;
    const isBody = isSanitizeBodyPartName(name) || isSanitizeCommentFamilyName(name);
    const isGeneric = isSanitizeGenericTextName(name);
    if (!isBody && !isGeneric) continue;
    let xml: string;
    try {
      xml = entry.getData().toString('utf8');
    } catch {
      continue;
    }
    if (!xml.includes('<')) continue;
    if (isBody) {
      const paraRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;
      const re = new RegExp(paraRe.source, 'g');
      let idx = 0;
      let m: RegExpExecArray | null;
      let paraHits = 0;
      while ((m = re.exec(xml)) !== null) {
        const paraXml = m[0];
        let count = 0;
        try {
          count += redactBodyPiiInWordText(paraXml, false).count;
          count += redactTextNodePii(paraXml, false).count;
          if (isSanitizeCommentFamilyName(name)) count += redactAttributePii(paraXml, false).count;
        } catch {
          count = 0;
        }
        for (let k = 0; k < count; k++) pushCapped(`${name}#p${idx}`);
        paraHits += count;
        idx++;
        if (locations.length >= 1000) break;
      }
      if (idx === 0 || paraHits === 0) {
        try {
          const whole =
            redactBodyPiiInWordText(xml, false).count +
            redactTextNodePii(xml, false).count +
            (isSanitizeCommentFamilyName(name) ? redactAttributePii(xml, false).count : 0);
          const extra = whole - paraHits;
          for (let k = 0; k < extra; k++) pushCapped(`${name}#outside-p`);
        } catch {
          /* count-only best effort */
        }
      }
    } else {
      try {
        let whole = redactTextNodePii(xml, false).count;
        if (isSanitizeStyleFamilyName(name)) whole += redactAttributePii(xml, false).count;
        for (let k = 0; k < whole; k++) pushCapped(`${name}#text`);
      } catch {
        /* count-only best effort */
      }
    }
    if (locations.length >= 1000) break;
  }
  return locations;
}

/** True when both paths name one file: the same path, a link to it, or a second name (hard link) for it. */
async function isSameFile(a: string, b: string): Promise<boolean> {
  if (path.resolve(a) === path.resolve(b)) return true;
  try {
    const [sa, sb] = await Promise.all([fsp.stat(a), fsp.stat(b)]);
    return sa.dev === sb.dev && sa.ino === sb.ino;
  } catch {
    return false;
  }
}

async function pathExists(p: string): Promise<boolean> {
  try {
    await fsp.lstat(p);
    return true;
  } catch {
    return false;
  }
}

function sanitizedLine(input: string, output: string, report: SanitizeOutcome, bodyLocations: string): string {
  return (
    `SANITIZED ${input} -> ${output} ` +
    `(rsids=${report.removedRSIDs} authors=${report.purgedAuthors} ` +
    `exifBytes=${report.strippedExifBytes} pii=${report.purgedPII} ` +
    `bodyRedactions=${report.bodyPII} bodyLocations=${bodyLocations} ` +
    `revisions=${report.acceptedRevisions} comments=${report.strippedComments} hidden=${report.removedHiddenText} files=${report.filesTouched.length})`
  );
}

/** What is still in the output because the user said to keep it, in words. Empty when nothing was kept. */
function keptNotes(report: SanitizeOutcome): string[] {
  const notes: string[] = [];
  if (report.stillHolds.length > 0) notes.push(`still in the file, look before you send it: ${report.stillHolds.join('; ')}`);
  if (report.kept.revisions > 0) notes.push(`tracked changes kept (${report.kept.revisions} marks): deleted text is still readable in this file and the revision dates are kept`);
  if (report.kept.comments > 0) notes.push(`comments kept (${report.kept.comments}): the comment dates are kept`);
  if (report.kept.hiddenText > 0) notes.push(`hidden text kept (${report.kept.hiddenText} places): a reader can switch it on`);
  if (report.kept.macroParts.length > 0) notes.push(`macro or active-content parts kept: ${report.kept.macroParts.join(', ')}`);
  return notes;
}

/** Flags of earlier releases, and what to write now. */
const RENAMED_FLAGS: Record<string, string> = {
  '--client-safe': '--profile recipient --redact-pii',
  '--zero-retention': 'nothing (metadata is always removed)',
  '--accept-all-revisions': '--revisions accept',
  '--keep-revisions': '--revisions keep',
  '--strip-comments': '--comments remove',
  '--keep-comments': '--comments keep',
  '--strip-macros': '--macros strip',
  '--allow-macros': '--macros keep',
  '--metadata-only': '--revisions keep|accept --comments keep|remove (metadata is always removed, and the text is kept unless --redact-pii)',
};

/** The flags that take one of a fixed set of words. */
const CHOICE_FLAGS: Record<string, { key: 'profile' | 'revisions' | 'comments' | 'macros' | 'hiddenText'; values: readonly string[] }> = {
  '--profile': { key: 'profile', values: ['recipient'] },
  '--revisions': { key: 'revisions', values: ['accept', 'keep'] },
  '--comments': { key: 'comments', values: ['remove', 'keep'] },
  '--macros': { key: 'macros', values: ['strip', 'keep'] },
  '--hidden-text': { key: 'hiddenText', values: ['remove', 'keep'] },
};

/** The command: `sanitize <in.docx> <out.docx>`, with what to do about tracked changes, comments and macros when the document has them. */
export async function cmdSanitize(out: GlobalOpts, args: string[]): Promise<number> {
  if (hasHelpFlag(args)) return printCommandHelp(out, 'sanitize');
  let input: string | undefined;
  let output: string | undefined;
  let force = false;
  const choices: Record<string, string | boolean> = {};
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    const eq = a.startsWith('--') ? a.indexOf('=') : -1;
    const flag = eq > 0 ? a.slice(0, eq) : a;
    const value = (): string | undefined => (eq > 0 ? a.slice(eq + 1) : args[i + 1] !== undefined && !args[i + 1].startsWith('-') ? args[++i] : undefined);
    const choice = CHOICE_FLAGS[flag];
    if (choice) {
      const word = value();
      if (word === undefined || !choice.values.includes(word)) return usage(out, `sanitize: ${flag} takes ${choice.values.join(' or ')}`, true);
      choices[choice.key] = word;
    } else if (flag === '--replacement-author') {
      const name = value();
      if (name === undefined || name.trim() === '') return usage(out, 'sanitize --replacement-author requires a non-empty value', true);
      choices['replacementAuthor'] = name;
    } else if (a === '--redact-pii') choices['redactPii'] = true;
    else if (a === '--force') force = true;
    else if (RENAMED_FLAGS[flag] !== undefined) return usage(out, `sanitize: ${flag} is no longer an option; write ${RENAMED_FLAGS[flag]}`, true);
    else if (a.startsWith('--')) return usage(out, `sanitize: unknown flag "${a}"`, true);
    else if (!input) input = a;
    else if (!output) output = a;
    else return usage(out, 'sanitize takes exactly <in.docx> <out.docx>', true);
  }
  if (!input || !output) return usage(out, 'sanitize requires <in.docx> <out.docx>', true);
  // sanitize writes a new file: never over its own input, and over another file only with --force.
  if (await isSameFile(input, output)) {
    return usage(out, `sanitize: <in.docx> and <out.docx> are the same file ("${path.basename(output)}"); give a different output path`, true);
  }
  if (!force && (await pathExists(output))) {
    return usage(out, `sanitize: destination "${path.basename(output)}" already exists (refusing to overwrite without --force)`, true);
  }
  let buf: Buffer;
  try {
    buf = await readDocx(input);
  } catch (err: unknown) {
    return failHuman(out, err, { file: input, fallbackCode: 'E_IO' });
  }
  try {
    const { buffer, report } = sanitizeDocxBuffer(buf, choices as SanitizeChoices);
    const stripped = choices['macros'] === 'strip' || (choices['macros'] === undefined && choices['profile'] === 'recipient');
    const refusal = macroOutputRefusal('sanitize', output, report.macroParts, stripped);
    if (refusal) return usage(out, refusal, true);
    await assertValidDocx(buffer, 'Sanitized document', { officeVersion: out.officeVersion });
    await writeDocx(output, buffer);
    const redacted = choices['redactPii'] === true;
    // Where the redactions were made: read from the input, so without the parts that this run removed (comments, their list).
    const kept = new Set(new AdmZip(buffer).getEntries().map((entry) => entry.entryName));
    const bodyLocations = redacted && report.bodyPII > 0 ? collectBodyPiiLocations(buf).filter((at) => kept.has(at.split('#')[0])) : [];
    const shown = bodyLocations.length > 0 ? bodyLocations.slice(0, 20).join(',') + (bodyLocations.length > 20 ? `,+${bodyLocations.length - 20} more` : '') : 'none';
    print(out, sanitizedLine(input, output, report, shown));
    const warnings = keptNotes(report);
    // Sanitize cleans the output only: the history beside the input keeps every earlier version.
    if (await getHistory(input).then((entries) => entries.length > 0, () => false)) {
      warnings.push(`the history of "${path.basename(input)}" (in the .astra folder beside it) still holds earlier versions with what was removed; do not send that folder`);
    }
    if (!out.json) {
      printStderr(piiNote(report, redacted));
      if (warnings.length > 0) printStderr(`${CLI_NAME}: sanitize WARNING: ${warnings.join(' + ')}.`);
    }
    printJson(out, { ok: true, input, output, report, bodyLocations, kept: report.kept, piiCoverage: PII_COVERAGE, ...(warnings.length > 0 ? { warnings } : {}) });
    return EXIT_OK;
  } catch (err: unknown) {
    if (err instanceof SanitizeChoiceError) {
      const flags: Record<string, string> = { revisions: '--revisions accept|keep', comments: '--comments remove|keep', macros: '--macros strip|keep', hiddenText: '--hidden-text remove|keep' };
      return failWithCode(
        out,
        err.message,
        'E_NEEDS_CHOICE',
        { found: err.details.found, requiredOptions: err.details.requiredOptions },
        `add ${err.details.requiredOptions.map((o) => flags[o] ?? o).join(' and ')}, or --profile recipient to accept tracked changes and remove comments, macros and hidden text`
      );
    }
    return failHuman(out, err, { file: input, fallbackCode: 'E_VALIDATION' });
  }
}
