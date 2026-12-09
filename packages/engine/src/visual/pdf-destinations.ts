/**
 * Reads the named destinations of a PDF that LibreOffice wrote: for each bookmark of the document, the page it is on.
 * LibreOffice writes them with the filter option `ExportBookmarksToPDFDestination`. The reader is plain JavaScript and
 * needs no other program (a PDF export must keep working with LibreOffice alone).
 *
 * It reads the file the way LibreOffice writes it: objects in the body, no object streams. A PDF in any other layout
 * gives `null`, and the caller says that the layout could not be read.
 */

const MAX_PDF_BYTES = 256 * 1024 * 1024;

function objectBodies(text: string): Map<number, string> {
  const starts: Array<{ num: number; at: number }> = [];
  const header = /(?:^|[\r\n])(\d+) (\d+) obj\b/g;
  for (let m = header.exec(text); m; m = header.exec(text)) starts.push({ num: Number(m[1]), at: m.index + m[0].length });
  const bodies = new Map<number, string>();
  for (let i = 0; i < starts.length; i++) {
    const end = text.indexOf('endobj', starts[i].at);
    // A stream's bytes are never read: the dictionary stops where the stream starts.
    let body = text.slice(starts[i].at, end === -1 ? undefined : end);
    const stream = body.indexOf('stream');
    if (stream !== -1) body = body.slice(0, stream);
    bodies.set(starts[i].num, body);
  }
  return bodies;
}

const refOf = (body: string, key: string): number | null => {
  const m = new RegExp(`/${key}\\s+(\\d+)\\s+\\d+\\s+R`).exec(body);
  return m ? Number(m[1]) : null;
};

function pageObjects(bodies: Map<number, string>, rootPages: number): number[] {
  const out: number[] = [];
  const seen = new Set<number>();
  const walk = (num: number): void => {
    if (seen.has(num)) return;
    seen.add(num);
    const body = bodies.get(num);
    if (!body) return;
    const kids = /\/Kids\s*\[([^\]]*)\]/.exec(body);
    if (!kids) {
      out.push(num);
      return;
    }
    for (const ref of kids[1].matchAll(/(\d+)\s+\d+\s+R/g)) walk(Number(ref[1]));
  };
  walk(rootPages);
  return out;
}

/** Destination name (as written in the file) to the 1-based physical page; `null` when the file cannot be read. */
export function readNamedDestinations(pdf: Buffer): Map<string, number> | null {
  if (pdf.length > MAX_PDF_BYTES || pdf.length < 8 || pdf.toString('latin1', 0, 5) !== '%PDF-') return null;
  const text = pdf.toString('latin1');
  if (text.includes('/ObjStm')) return null;
  const bodies = objectBodies(text);
  const roots = [...text.matchAll(/\/Root\s+(\d+)\s+\d+\s+R/g)];
  const root = roots.length ? bodies.get(Number(roots[roots.length - 1][1])) : undefined;
  if (!root) return null;
  const pagesRef = refOf(root, 'Pages');
  if (pagesRef === null) return null;
  const pageNumbers = pageObjects(bodies, pagesRef);
  if (pageNumbers.length === 0) return null;
  const pageOf = new Map(pageNumbers.map((num, index) => [num, index + 1]));

  const destsRef = refOf(root, 'Dests');
  let dests: string | undefined;
  if (destsRef !== null) dests = bodies.get(destsRef);
  else {
    const inline = /\/Dests\s*<<([\s\S]*?)>>/.exec(root);
    dests = inline?.[1];
  }
  const out = new Map<string, number>();
  if (!dests) return out;
  for (const m of dests.matchAll(/\/([^\s[\]<>/()]+)\s*(?:\[|<<\s*\/D\s*\[)\s*(\d+)\s+\d+\s+R/g)) {
    const page = pageOf.get(Number(m[2]));
    if (page !== undefined) out.set(m[1], page);
  }
  return out;
}

const hex = (c: string): string => Buffer.from(c, 'utf8').toString('hex').toUpperCase();

/**
 * The ways a bookmark name can be written as a PDF name. LibreOffice writes every character other than a letter or
 * digit as its two hex digits (`_Toc1_2` is `5FToc15F2`); the standard form is `#5F`. Both are tried, and the plain name.
 */
export function destinationNameCandidates(name: string): string[] {
  const all = (prefix: string): string => [...name].map((c) => (/[A-Za-z0-9]/.test(c) ? c : prefix + hex(c))).join('');
  const underscoreOnly = [...name].map((c) => (c === '_' ? hex(c) : c)).join('');
  return [...new Set([name, all(''), all('#'), underscoreOnly])];
}

/** The page of a bookmark in the destinations read from a PDF, or `undefined` when the PDF has no such destination. */
export function destinationPage(dests: ReadonlyMap<string, number>, name: string): number | undefined {
  for (const candidate of destinationNameCandidates(name)) {
    const page = dests.get(candidate);
    if (page !== undefined) return page;
  }
  return undefined;
}
