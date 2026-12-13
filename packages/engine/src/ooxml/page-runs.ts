/** The runs of page numbers of a document: a section with a start number of its own begins a new run. */
import { END_BOOKMARK } from './end-bookmark';

/** For each section, in order, the run of numbers it is in, counted from 0. */
export function numberingRuns(sectPrs: readonly Element[]): number[] {
  let run = 0;
  return sectPrs.map((sectPr, i) => {
    const restarts = Array.from(sectPr.childNodes).some((n) => n.nodeType === 1 && (n as Element).tagName === 'w:pgNumType' && (n as Element).hasAttribute('w:start'));
    if (i > 0 && restarts) run++;
    return run;
  });
}

/** The bookmark that ends a run, of `count` runs: the last run ends where the document ends. */
export function runBookmark(run: number, count: number): string {
  return run === count - 1 ? END_BOOKMARK : `${END_BOOKMARK}_${run + 1}`;
}
