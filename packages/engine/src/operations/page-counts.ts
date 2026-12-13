/**
 * `{pages}` counts the pages of the numbering it is in. A section that starts its numbering again (`pageNumberStart`) begins a new run of
 * numbers; a footer or header counts a run with `PAGEREF` to a bookmark at the end of that run: `_AstraEnd` for the last run, `_AstraEnd_<n>`
 * for the n-th before it. A part that sections of two runs share, by inheritance, is given to the later run as a copy of its own, since one
 * field cannot count both. A save keeps each bookmark at the end of its run.
 */
import type { DocumentAST } from '../ast';
import type { DocxParser } from '../parser';
import { HeaderFooterManipulator } from '../manipulators/header-footer';
import { END_BOOKMARK } from '../ooxml/end-bookmark';
import { numberingRuns, runBookmark } from '../ooxml/page-runs';

const PAGE_TYPES = ['default', 'first', 'even'] as const;
const PART_TYPES = ['header', 'footer'] as const;
const COUNT = new RegExp(`PAGEREF ${END_BOOKMARK}(?:_\\d+)?(?![\\w])`, 'g');

const children = (el: Element, tag: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).tagName === tag);

export function keepPageCounts(ast: DocumentAST, parser?: DocxParser): void {
  if (!parser) return;
  const zip = parser.getZipAdapter();
  const counting = (zip.entryNames?.() ?? []).some((name) => /^word\/(header|footer)\d*\.xml$/.test(name) && zip.readText(name).includes(`PAGEREF ${END_BOOKMARK}`));
  if (!counting) return;
  const sectPrs = parser.getSectPrElements();
  const runs = numberingRuns(sectPrs);
  const count = runs[runs.length - 1] + 1;

  const relsPath = 'word/_rels/document.xml.rels';
  for (const targetType of PART_TYPES) {
    for (const pageType of PAGE_TYPES) {
      const reference = (sectPr: Element): Element | undefined => children(sectPr, `w:${targetType}Reference`).find((r) => (r.getAttribute('w:type') || 'default') === pageType);
      let inherited: string | undefined;
      const inUse = sectPrs.map((sectPr) => (inherited = reference(sectPr)?.getAttribute('r:id') || inherited));
      for (const rId of new Set(inUse.filter((id): id is string => !!id))) {
        const target = new RegExp(`<Relationship\\b[^>]*\\bId="${rId}"[^>]*>`).exec(zip.readText(relsPath))?.[0].match(/\bTarget="\/?(?:word\/)?([^"]+)"/)?.[1];
        const partPath = target ? `word/${target}` : undefined;
        if (!partPath || !zip.hasFile(partPath)) continue;
        const xml = zip.readText(partPath);
        if (!COUNT.test(xml)) continue;
        COUNT.lastIndex = 0;
        const using = [...new Set(inUse.map((id, i) => (id === rId ? runs[i] : -1)).filter((run) => run >= 0))];
        const counted = (run: number): string => xml.replace(COUNT, `PAGEREF ${runBookmark(run, count)}`);
        for (const run of using.slice(1)) {
          const sections = inUse.map((id, i) => (id === rId && runs[i] === run ? i : -1)).filter((i) => i >= 0);
          const [first, ...rest] = sections;
          const sectPr = sectPrs[first];
          reference(sectPr)?.parentNode?.removeChild(reference(sectPr)!);
          const hadTitlePage = children(sectPr, 'w:titlePg').length > 0;
          const made = new HeaderFooterManipulator(ast, parser).setHeaderFooter({ targetType, pageType, sectionIndex: first, xmlContent: counted(run) });
          // Giving a section a first-page part must not turn its first page on.
          if (!hadTitlePage) for (const el of children(sectPr, 'w:titlePg')) sectPr.removeChild(el);
          const relsOf = (path: string): string => path.replace(/([^/]+)$/, '_rels/$1.rels');
          if (zip.hasFile(relsOf(partPath))) zip.writeText(relsOf(made.partPath), zip.readText(relsOf(partPath)));
          for (const i of rest) {
            const own = reference(sectPrs[i]);
            if (own) own.setAttribute('r:id', made.rId);
          }
        }
        const kept = counted(using[0]);
        if (kept !== xml) zip.writeText(partPath, kept);
      }
    }
  }
}
