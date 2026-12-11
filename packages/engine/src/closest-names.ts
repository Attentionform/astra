/**
 * Names that are close to a name that was given: ignoring case and separators, then a known word, then a short edit distance. A module of its own with
 * no imports, so that the guide parser and the operation hints can both use it without one importing the other.
 */
function distance(a: string, b: string): number {
  if (a === b) return 0;
  let previous = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    const row = [i];
    for (let j = 1; j <= b.length; j++) {
      row.push(Math.min(previous[j] + 1, row[j - 1] + 1, previous[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)));
    }
    previous = row;
  }
  return previous[b.length];
}

export const squash = (name: string): string => name.toLowerCase().replace(/[^a-z0-9]/g, '');

/**
 * The candidates closest to `given`, best first (at most two): a match that ignores case and separators,
 * then a known word for it, then a short edit distance.
 */
export function closestNames(given: string, candidates: readonly string[], words: Record<string, string> = {}): string[] {
  const key = squash(given);
  if (!key) return [];
  const exact = candidates.filter((c) => squash(c) === key);
  if (exact.length > 0) return exact.slice(0, 2);
  const word = words[key];
  if (word && candidates.includes(word)) return [word];
  const limit = Math.max(2, Math.ceil(key.length / 4));
  return candidates
    .map((c) => ({ c, d: distance(key, squash(c)) }))
    .filter((x) => x.d <= limit)
    .sort((x, y) => x.d - y.d || x.c.localeCompare(y.c))
    .slice(0, 2)
    .map((x) => x.c);
}
