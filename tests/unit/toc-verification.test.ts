/**
 * The page numbers of a table of contents in a PDF or a page preview: how they are checked, and what the result says
 * (`toc.status`). The check itself is run with a stand-in layout (to prove the loop: fill, draw again, settle or give up)
 * and with the real LibreOffice on a long document with roman front matter, a restart and an appendix lettered A, B, C.
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { createHash } from 'crypto';
import {
  AdmZip,
  convertDocxToPdfDetailed,
  hasPdfBackend,
  printedPageLabel,
  readNamedDestinations,
  renderDocxToImages,
  renderWithTocCheck,
  resetRendererBreakersForTesting,
  tocNotes,
  type TocReport,
  type VisualTestHooks,
} from '@attentionform/astra-engine';
import { buildTocDocument, pagesOf } from '../helpers/toc-doc';
import { fakePsHooks } from '../helpers/fake-ps';
import { DocxParser } from '@attentionform/astra-engine';

const documentXml = (docx: Buffer): string => new AdmZip(docx).readAsText('word/document.xml');
/** The numbers written in the table of contents, in order. */
function written(docx: Buffer): string[] {
  const xml = documentXml(docx);
  return [...xml.matchAll(/<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/g)].map((m) => [...m[1].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).slice(-1)[0] ?? '');
}
const sha = (b: Buffer): string => createHash('sha256').update(b).digest('hex');

let doc: Buffer;
beforeEach(async () => {
  doc = await buildTocDocument({ chapters: 3, appendices: 1 });
});

describe('printed page numbers from the sections', () => {
  const sections = [
    { type: 'nextPage', marker: 'a', format: 'lowerRoman', start: 1 },
    { type: 'nextPage', marker: 'b', format: 'decimal', start: 1 },
    { type: 'nextPage', marker: 'c', format: 'upperLetter', start: 1 },
  ];
  const starts = new Map([['a', 1], ['b', 4], ['c', 40]]);
  const label = (page: number) => {
    const r = printedPageLabel(sections, starts, page);
    return 'label' in r ? r.label : r.problem;
  };
  it('roman front matter, a restart at 1, then letters', () => {
    expect([1, 2, 3, 4, 5, 39, 40, 41, 66].map(label)).toEqual(['i', 'ii', 'iii', '1', '2', '36', 'A', 'B', 'AA']);
  });
  it('a section without a start continues after the last page of the one before', () => {
    const cont = [{ type: 'nextPage', marker: 'a', start: 5 }, { type: 'nextPage', marker: 'b' }];
    const r = printedPageLabel(cont, new Map([['a', 1], ['b', 3]]), 4);
    expect(r).toEqual({ label: '8' });
  });
  it('a restart in the middle of a page, and a number format Word has but ASTra does not read, are named problems', () => {
    const mid = [{ type: 'nextPage', marker: 'a' }, { type: 'continuous', marker: 'b', start: 1 }];
    expect(printedPageLabel(mid, new Map([['a', 1], ['b', 1]]), 1)).toMatchObject({ problem: expect.stringMatching(/middle of a page/) });
    const odd = [{ type: 'nextPage', marker: 'a', format: 'chicago' }];
    expect(printedPageLabel(odd, new Map([['a', 1]]), 1)).toMatchObject({ problem: expect.stringMatching(/chicago/) });
  });
});

describe('reading the destinations of a PDF', () => {
  const pdf = Buffer.from(
    [
      '%PDF-1.7',
      '1 0 obj\n<</Type/Page/Parent 3 0 R>>\nendobj',
      '2 0 obj\n<</Type/Page/Parent 3 0 R>>\nendobj',
      '3 0 obj\n<</Type/Pages/Kids[1 0 R 2 0 R]/Count 2>>\nendobj',
      '4 0 obj\n<</5FToc15F1[2 0 R/XYZ 72 700 0]\n/astra5Fsec5F1[1 0 R/XYZ 72 720 0]\n>>\nendobj',
      '5 0 obj\n<</Type/Catalog/Pages 3 0 R\n/Dests 4 0 R>>\nendobj',
      'trailer\n<</Root 5 0 R>>',
    ].join('\n')
  );
  it('gives the page of each bookmark, whichever way the name is written', () => {
    const dests = readNamedDestinations(pdf)!;
    expect(dests.get('5FToc15F1')).toBe(2);
    expect(dests.get('astra5Fsec5F1')).toBe(1);
  });
  it('a file in another layout is not read', () => {
    expect(readNamedDestinations(Buffer.from('%PDF-1.7\n1 0 obj\n<</Type/ObjStm>>\nendobj'))).toBeNull();
    expect(readNamedDestinations(Buffer.from('not a pdf'))).toBeNull();
  });
});

describe('the check, with a stand-in layout', () => {
  /** The sections of the document start on pages 1, 3 and 9. */
  const SECTION_PAGE: Record<string, number> = { astra_sec_1: 1, astra_sec_2: 3, astra_sec_3: 9 };
  const layout = (pageOf: (name: string, call: number) => number) => {
    let call = 0;
    return (_pdf: Buffer, names: string[]) => {
      call += 1;
      return new Map(names.map((n) => [n, SECTION_PAGE[n] ?? pageOf(n, call)] as [string, number]));
    };
  };

  it('fills the numbers, draws again and finds them settled: verified, in two renders', async () => {
    const seen: Array<{ destinations: boolean; numbers: string[] }> = [];
    const result = await renderWithTocCheck(
      doc,
      async (bytes, { destinations }) => {
        seen.push({ destinations, numbers: written(bytes) });
        return Buffer.from('pdf');
      },
      { readLayout: layout(() => 2) }
    );
    expect(result.toc).toEqual({ status: 'verified', renders: 2 });
    expect(seen).toHaveLength(2);
    // The first draw holds the estimates; the second holds the numbers read from the layout.
    expect(seen[0].numbers.some((n) => n !== 'ii')).toBe(true);
    expect(seen[1].numbers.length).toBeGreaterThan(0);
    expect(seen[1].numbers.every((n) => n === 'ii')).toBe(true);
    expect(seen.every((s) => s.destinations)).toBe(true);
  });

  it('a heading that moves on every pass never settles: unverified after three renders, and the entry is named', async () => {
    let renders = 0;
    const result = await renderWithTocCheck(
      doc,
      async () => {
        renders += 1;
        return Buffer.from('pdf');
      },
      { readLayout: layout((n, call) => (n === 'x' ? 0 : 2 + call)) }
    );
    expect(renders).toBe(3);
    expect(result.toc.status).toBe('unverified');
    expect(result.toc.reason).toMatch(/did not settle in 3 renders/);
    expect(result.toc.renders).toBe(3);
    expect(result.toc.entries?.length).toBeGreaterThan(0);
    expect(result.toc.entries![0]).toMatchObject({ problem: expect.stringMatching(/kept changing/) });
  });

  it('an entry with no heading to find (typed by hand) makes the result unverified, and the others are still filled', async () => {
    const zip = new AdmZip(doc);
    // The first entry loses its link: a typed entry.
    const xml = zip.readAsText('word/document.xml').replace(/<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/, '$1');
    zip.updateFile('word/document.xml', Buffer.from(xml));
    const seen: string[][] = [];
    const result = await renderWithTocCheck(
      zip.toBuffer(),
      async (bytes) => {
        seen.push(written(bytes));
        return Buffer.from('pdf');
      },
      { readLayout: layout(() => 4) }
    );
    expect(result.toc.status).toBe('unverified');
    expect(result.toc.entries).toHaveLength(1);
    expect(result.toc.entries![0].problem).toMatch(/no link to a heading/);
    expect(result.toc.entries![0].entry).toBe('Foreword');
    expect(seen.at(-1)!.slice(1).every((n) => n === '2')).toBe(true);
  });

  it('a layout that cannot be read is unverified, and says so', async () => {
    const result = await renderWithTocCheck(doc, async () => Buffer.from('pdf'), { readLayout: () => null });
    expect(result.toc).toMatchObject({ status: 'unverified', reason: expect.stringMatching(/could not be read/), renders: 1 });
  });

  it('a document with no table of contents is drawn once, as it is, and says none', async () => {
    const calls: boolean[] = [];
    const plain = DocxParser.createNewDocument('blank').rezip();
    const result = await renderWithTocCheck(plain, async (_b, { destinations }) => (calls.push(destinations), Buffer.from('pdf')));
    expect(result.toc).toEqual({ status: 'none' });
    expect(calls).toEqual([false]);
  });

  it('the notes name a warning for unverified, a note for not-checked, and nothing for verified or none', () => {
    expect(tocNotes({ status: 'verified' })).toEqual([]);
    expect(tocNotes({ status: 'none' })).toEqual([]);
    expect(tocNotes({ status: 'not-checked' })[0]).toMatch(/Word drew this file/);
    const unverified: TocReport = { status: 'unverified', reason: 'x', entries: [{ entry: 'Foreword', written: '1', actual: '2', problem: 'moved' }] };
    expect(tocNotes(unverified)).toEqual(['table of contents: the page numbers are NOT verified (x)', '  "Foreword": moved (written 1, page 2)']);
  });
});

const have = (bin: string): boolean => spawnSync(bin, ['--version'], { stdio: 'ignore' }).status !== null && !spawnSync(bin, ['--version'], { stdio: 'ignore' }).error;
const HAVE_LIBREOFFICE = hasPdfBackend();
const realIt = HAVE_LIBREOFFICE ? it : it.skip;

describe('with LibreOffice, on a long document', () => {
  let tmp: string;
  beforeEach(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-toc-'));
  });
  afterEach(() => fs.rmSync(tmp, { recursive: true, force: true }));

  realIt(
    'every number in the table of contents is the printed page of its heading: roman, a restart and letters (40 pages)',
    async () => {
      const long = await buildTocDocument({ chapters: 10, appendices: 3 });
      const before = sha(long);
      const out = path.join(tmp, 'long.pdf');
      const result = await convertDocxToPdfDetailed(long, out, { renderer: 'libreoffice' });
      expect(result.renderer.used).toBe('libreoffice');
      expect(result.toc.status).toBe('verified');
      expect(result.toc.renders).toBeGreaterThanOrEqual(2);
      expect(result.toc.renders).toBeLessThanOrEqual(3);
      // The file the user has is not changed by the check.
      expect(sha(long)).toBe(before);

      if (!have('pdftotext')) return;
      const text = spawnSync('pdftotext', ['-layout', out, '-'], { encoding: 'utf8' }).stdout;
      const pages = pagesOf(text);
      expect(pages.length).toBeGreaterThanOrEqual(30);
      const tocLines = new Map<string, string>();
      for (const line of pages[0].lines) {
        const m = /^(.+?)\.{3,}\s*(\S+)$/.exec(line);
        if (m) tocLines.set(m[1].trim(), m[2]);
      }
      const real = new Map<string, string>();
      pages.forEach((page, index) => {
        if (index === 0) return;
        for (const line of page.lines) if (/^(Foreword|Chapter \d+( details)?|Appendix \d)$/.test(line) && !real.has(line)) real.set(line, page.label);
      });
      expect(real.size).toBe(1 + 10 * 2 + 3);
      for (const [heading, label] of real) expect(tocLines.get(heading), heading).toBe(label);
      expect(new Set(real.values())).toContain('ii');
      expect(new Set(real.values())).toContain('A');
    },
    240_000
  );

  realIt(
    'requireVerifiedToc writes a verified file, refuses an unverified one, and passes a document with no table of contents',
    async () => {
      const ok = path.join(tmp, 'ok.pdf');
      expect((await convertDocxToPdfDetailed(doc, ok, { renderer: 'libreoffice', requireVerifiedToc: true })).toc.status).toBe('verified');
      expect(fs.existsSync(ok)).toBe(true);

      const zip = new AdmZip(doc);
      zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:hyperlink [^>]*>([\s\S]*?)<\/w:hyperlink>/, '$1')));
      const typed = zip.toBuffer();
      const refused = path.join(tmp, 'refused.pdf');
      await expect(convertDocxToPdfDetailed(typed, refused, { renderer: 'libreoffice', requireVerifiedToc: true })).rejects.toMatchObject({ code: 'E_VALIDATION', remedy: expect.stringMatching(/entries named/) });
      expect(fs.existsSync(refused)).toBe(false);
      // Without the option the same file is written, with the warning in the result.
      const written2 = path.join(tmp, 'written.pdf');
      const result = await convertDocxToPdfDetailed(typed, written2, { renderer: 'libreoffice' });
      expect(result.toc.status).toBe('unverified');
      expect(fs.existsSync(written2)).toBe(true);

      const none = path.join(tmp, 'none.pdf');
      const plain = DocxParser.createNewDocument('blank').rezip();
      expect((await convertDocxToPdfDetailed(plain, none, { renderer: 'libreoffice', requireVerifiedToc: true })).toc).toEqual({ status: 'none' });
    },
    240_000
  );

  realIt(
    'the page preview reports the same result, and a PDF export needs no Poppler',
    async () => {
      // A pdftoppm that records that it ran and fails: the PDF export must not start it.
      const bin = path.join(tmp, 'bin');
      fs.mkdirSync(bin);
      const marker = path.join(tmp, 'poppler-ran');
      fs.writeFileSync(path.join(bin, 'pdftoppm'), `#!/bin/sh\ntouch '${marker}'\nexit 1\n`, { mode: 0o755 });
      const savedPath = process.env.PATH;
      process.env.PATH = `${bin}${path.delimiter}${savedPath}`;
      try {
        const out = path.join(tmp, 'x.pdf');
        expect((await convertDocxToPdfDetailed(doc, out, { renderer: 'libreoffice' })).toc.status).toBe('verified');
        expect(fs.existsSync(marker)).toBe(false);
      } finally {
        process.env.PATH = savedPath;
      }
      if (!have('pdftoppm')) return;
      const preview = await renderDocxToImages(doc, { renderer: 'libreoffice', pdfToImage: 'poppler', maxPages: 1 });
      expect(preview.toc).toMatchObject({ status: 'verified' });
      expect(preview.images).toHaveLength(1);
    },
    240_000
  );
});

describe('with Word', () => {
  const WORD = { exe: 'C:\\Office\\WINWORD.EXE', version: 16 };
  const winHooks: VisualTestHooks = { platform: 'win32', word: WORD, windowsRenderer: true, ...fakePsHooks, wordRetryPauseMs: [0, 0] };
  let tmp: string;
  beforeEach(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-toc-word-'));
    process.env.FAKE_PS_MODE = 'ok';
    resetRendererBreakersForTesting();
  });
  afterEach(() => {
    delete process.env.FAKE_PS_MODE;
    fs.rmSync(tmp, { recursive: true, force: true });
    resetRendererBreakersForTesting();
  });

  it('Word calculates its own page numbers: not-checked, and none for a document without a table of contents', async () => {
    const withToc = await convertDocxToPdfDetailed(doc, path.join(tmp, 'a.pdf'), { renderer: 'word', testHooks: winHooks });
    expect(withToc.renderer.used).toBe('word');
    expect(withToc.toc).toEqual({ status: 'not-checked' });
    const plain = await convertDocxToPdfDetailed(DocxParser.createNewDocument('blank').rezip(), path.join(tmp, 'b.pdf'), { renderer: 'word', testHooks: winHooks });
    expect(plain.toc).toEqual({ status: 'none' });
  });

  it('requireVerifiedToc refuses a Word render of a table of contents before anything is written, and says to use LibreOffice', async () => {
    const out = path.join(tmp, 'c.pdf');
    await expect(convertDocxToPdfDetailed(doc, out, { renderer: 'word', requireVerifiedToc: true, testHooks: winHooks })).rejects.toMatchObject({
      code: 'E_VALIDATION',
      remedy: expect.stringMatching(/libreoffice/),
    });
    expect(fs.existsSync(out)).toBe(false);
  });
});
