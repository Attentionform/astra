type DiffChunk = { type: 'equal' | 'delete' | 'insert'; text: string };

import { resolveDeterministicZipDate, resolveReproducibleMode } from '../zip-hardening';
import { stripIllegalXmlChars } from './xml-text';

/** Normalize the (explicit, env) overload: first arg may be legacy env object. */
function splitDateArgs(
  explicitOrEnv?: boolean | NodeJS.ProcessEnv,
  env?: NodeJS.ProcessEnv
): { explicit: boolean | undefined; env: NodeJS.ProcessEnv } {
  if (typeof explicitOrEnv === 'boolean') {
    return { explicit: explicitOrEnv, env: env ?? process.env };
  }
  if (explicitOrEnv && typeof explicitOrEnv === 'object') {
    return { explicit: undefined, env: explicitOrEnv };
  }
  return { explicit: undefined, env: env ?? process.env };
}

/**
 * R-7 deterministic revision stamps (deterministic-by-default).
 *
 * Honors SOURCE_DATE_EPOCH (seconds since unix epoch), the same env var the
 * zip layer uses for entry headers (see zip-hardening.ts
 * resolveDeterministicZipDate). Parsing mirrors that helper (trim, Number,
 * finite, >= 0, valid Date); absent/invalid falls back to the deterministic
 * epoch (1980-01-01Z or SOURCE_DATE_EPOCH when set) when reproducible, or to
 * wall-clock when opted out via explicit false, ASTRA_REPRODUCIBLE=0, or
 * ASTRA_NO_REPRODUCIBLE=1.
 *
 * Default is deterministic: same input twice yields byte-identical w:date
 * stamps without any env. Opt-out restores wall-clock. The explicit flag
 * threads through the save layer, so rezip({ reproducible: false }) fully
 * unpins already-minted stamps (see parser rezip normalization).
 */
export function deterministicDate(explicitOrEnv?: boolean | NodeJS.ProcessEnv, env?: NodeJS.ProcessEnv): Date {
  const { explicit, env: effEnv } = splitDateArgs(explicitOrEnv, env);
  try {
    if (!resolveReproducibleMode(explicit, effEnv)) return new Date();
    return resolveDeterministicZipDate(effEnv);
  } catch {
    try {
      return new Date(Date.UTC(1980, 0, 1, 0, 0, 0));
    } catch {
      return new Date();
    }
  }
}

/** Revision w:date in full ISO form (millis kept, matches legacy delete path). */
export function deterministicRevisionIso(explicitOrEnv?: boolean | NodeJS.ProcessEnv, env?: NodeJS.ProcessEnv): string {
  const { explicit, env: effEnv } = splitDateArgs(explicitOrEnv, env);
  return deterministicDate(explicit, effEnv).toISOString();
}

/** Comment w:date in Word form (millis stripped, matches legacy comments path). */
export function deterministicCommentIso(explicitOrEnv?: boolean | NodeJS.ProcessEnv, env?: NodeJS.ProcessEnv): string {
  const { explicit, env: effEnv } = splitDateArgs(explicitOrEnv, env);
  return deterministicDate(explicit, effEnv).toISOString().replace(/\.\d{3}Z$/, 'Z');
}

/**
 * Who and when for a revision: the caller's author, else the document default, else "ASTra";
 * the caller's date, else the current time (or the pinned stamp when output is reproducible).
 * Every revision writer goes through here so they cannot disagree about either.
 */
export function resolveRevisionStamp(
  explicitAuthor: unknown,
  explicitDate: unknown,
  settingsAuthor: unknown,
): { author: string; date: string } {
  const date = typeof explicitDate === 'string' && explicitDate.trim() !== '' ? explicitDate : deterministicRevisionIso();
  return { author: resolveDeterministicAuthor(explicitAuthor, settingsAuthor), date };
}

/** Env var naming the document's default author for revisions and comments that do not give one. */
export const AUTHOR_ENV = 'ASTRA_AUTHOR';

/** The author a freshly opened document starts with: ASTRA_AUTHOR when set, else "ASTra". */
export function resolveDefaultAuthor(env: NodeJS.ProcessEnv = process.env): string {
  const raw = env?.[AUTHOR_ENV];
  const author = typeof raw === 'string' ? stripIllegalXmlChars(raw).trim().slice(0, 128) : '';
  return author !== '' ? author : 'ASTra';
}

/**
 * Author stamps are already deterministic (explicit op author or
 * settings.defaultAuthor, fallback 'ASTra'); no wall-clock feeds them. This
 * helper centralizes that fallback so the deterministic path has one
 * documented author route alongside the date helper.
 */
export function resolveDeterministicAuthor(
  explicit: unknown,
  settingsAuthor: unknown,
): string {
  for (const candidate of [explicit, settingsAuthor]) {
    if (typeof candidate !== 'string') continue;
    const author = stripIllegalXmlChars(candidate);
    if (author.trim() !== '') return author;
  }
  return 'ASTra';
}

export function wordDiff(oldText: string, newText: string): DiffChunk[] {
  if (oldText === newText) {
    return oldText.length > 0 ? [{ type: 'equal', text: oldText }] : [];
  }

  const oldWords = oldText.split(/(\s+)/);
  const newWords = newText.split(/(\s+)/);

  // Compute LCS grid
  const m = oldWords.length;
  const n = newWords.length;

  if (m * n > 2_500_000) {
    const fallback: DiffChunk[] = [];
    if (oldText.length > 0) {
      fallback.push({ type: 'delete', text: oldText });
    }
    if (newText.length > 0) {
      fallback.push({ type: 'insert', text: newText });
    }
    return fallback;
  }

  const c = Array(m + 1).fill(0).map(() => Array(n + 1).fill(0));

  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (oldWords[i - 1] === newWords[j - 1]) {
        c[i][j] = c[i - 1][j - 1] + 1;
      } else {
        c[i][j] = Math.max(c[i][j - 1], c[i - 1][j]);
      }
    }
  }

  // Backtrack to build chunks
  const chunks: DiffChunk[] = [];
  let i = m, j = n;
  while (i > 0 || j > 0) {
    if (i > 0 && j > 0 && oldWords[i - 1] === newWords[j - 1]) {
      chunks.unshift({ type: 'equal', text: oldWords[i - 1] });
      i--; j--;
    } else if (j > 0 && (i === 0 || c[i][j - 1] >= c[i - 1][j])) {
      chunks.unshift({ type: 'insert', text: newWords[j - 1] });
      j--;
    } else if (i > 0 && (j === 0 || c[i][j - 1] < c[i - 1][j])) {
      chunks.unshift({ type: 'delete', text: oldWords[i - 1] });
      i--;
    }
  }

  // Merge adjacent chunks of the same type
  const merged: DiffChunk[] = [];
  for (const chunk of chunks) {
    if (merged.length > 0 && merged[merged.length - 1].type === chunk.type) {
      merged[merged.length - 1].text += chunk.text;
    } else {
      merged.push(chunk);
    }
  }

  return merged;
}
