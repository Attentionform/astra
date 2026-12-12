/**
 * The `Header` and `Footer` sections of a style guide, written into a package. A section that the guide has writes the whole header or footer:
 * one paragraph with its left, centre and right text. It replaces the default (and even-page) parts of every section; first pages, such as a
 * cover, keep what they have. A header or footer that the guide says nothing about is not touched.
 */
import type AdmZip from '../adm-zip-safe';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { ensureEndBookmark } from '../ooxml/end-bookmark';
import { tokenRuns, type TokenValues } from '../ooxml/header-tokens';
import type { StyleGuideConfig, StyleGuideHeaderFooter } from './types';

type Kind = 'header' | 'footer';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const all = (root: Element | Document, tag: string): Element[] => Array.from(root.getElementsByTagName(tag));
const attr = (el: Element | undefined, name: string): number => Number(el?.getAttribute(name) ?? 0);

/** The width of the text of a section, in twips. */
function textWidth(sectPr: Element): number {
  const size = all(sectPr, 'w:pgSz')[0];
  const margins = all(sectPr, 'w:pgMar')[0];
  const width = attr(size, 'w:w') || 12240;
  return Math.max(720, width - attr(margins, 'w:left') - attr(margins, 'w:right') - attr(margins, 'w:gutter'));
}

/** The tab positions that the Header or Footer style sets, or null when the document has no such style. */
function styleTabs(zip: AdmZip, styleId: string): number[] | null {
  const xml = zip.getEntry('word/styles.xml') ? zip.readAsText('word/styles.xml') : '';
  const style = xml ? all(new DOMParser().parseFromString(xml, 'text/xml'), 'w:style').find((s) => s.getAttribute('w:styleId') === styleId) : undefined;
  return style ? all(style, 'w:tab').filter((t) => t.getAttribute('w:val') !== 'clear').map((t) => attr(t, 'w:pos')) : null;
}

/** The one paragraph of a header or footer: left text, then a tab to the centre and one to the right edge, as far as the guide uses them. */
function paragraph(spec: StyleGuideHeaderFooter, styleId: string, tabsOfStyle: number[] | null, width: number, values: TokenValues): string {
  const own: Array<[string, number]> = [];
  if (spec.center) own.push(['center', Math.round(width / 2)]);
  if (spec.right) own.push(['right', width]);
  const clear = own.length === 0 ? [] : (tabsOfStyle ?? []).filter((pos) => !own.some(([, at]) => at === pos));
  const tabs = [...clear.map((pos): [string, number] => ['clear', pos]), ...own].sort((a, b) => a[1] - b[1]);
  const pPr =
    (tabsOfStyle === null ? '' : `<w:pStyle w:val="${styleId}"/>`) +
    (tabs.length === 0 ? '' : `<w:tabs>${tabs.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`).join('')}</w:tabs>`);
  const tab = '<w:r><w:tab/></w:r>';
  const runs =
    tokenRuns(spec.left ?? '', values) +
    (spec.center ? tab + tokenRuns(spec.center, values) : '') +
    (spec.right ? tab + tokenRuns(spec.right, values) : '');
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
}

const partXml = (kind: Kind, body: string): string => {
  const root = kind === 'header' ? 'w:hdr' : 'w:ftr';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${root} xmlns:w="${W}" xmlns:r="${R}">${body}</${root}>`;
};

const usesPages = (spec: StyleGuideHeaderFooter | undefined): boolean => /\{pages\}/i.test(Object.values(spec ?? {}).join(' '));
const usesPage = (spec: StyleGuideHeaderFooter | undefined): boolean => /\{pages?\}/i.test(Object.values(spec ?? {}).join(' '));

/** Writes the header and footer of the guide into the package. Returns what a person should know, such as page numbers that were dropped. */
export function applyGuideHeaderFooter(zip: AdmZip, guide: StyleGuideConfig | undefined, values: TokenValues): string[] {
  const wanted = (['header', 'footer'] as const).filter((kind) => Object.values(guide?.[kind] ?? {}).some(Boolean));
  if (!guide || wanted.length === 0) return [];

  const dom = new DOMParser().parseFromString(zip.readAsText('word/document.xml'), 'text/xml');
  const relsPath = 'word/_rels/document.xml.rels';
  let rels = zip.readAsText(relsPath);
  let types = zip.readAsText('[Content_Types].xml');
  const sections = all(dom, 'w:sectPr').filter((s) => (s.parentNode as Element).tagName !== 'w:sectPrChange');
  if (sections.length === 0) return [];
  const targetOf = (id: string): string | undefined => {
    const rel = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0];
    const target = rel ? /Target="([^"]+)"/.exec(rel)?.[1] : undefined;
    return target === undefined ? undefined : `word/${target.replace(/^\/?word\//, '')}`;
  };
  const references = (section: Element, kind: Kind): Element[] => all(section, `w:${kind}Reference`);

  const notes: string[] = [];
  let numbered = false;
  for (const kind of wanted) {
    const styleId = kind === 'header' ? 'Header' : 'Footer';
    const tabsOfStyle = styleTabs(zip, styleId);
    const spec = guide[kind] as StyleGuideHeaderFooter;
    // The parts that pages after a first page show, each with the width of the section that shows it.
    const parts = new Map<string, number>();
    for (const section of sections) {
      for (const ref of references(section, kind)) {
        if (ref.getAttribute('w:type') === 'first') continue;
        const part = targetOf(ref.getAttribute('r:id') ?? '');
        if (part && !parts.has(part)) parts.set(part, textWidth(section));
      }
    }
    if (parts.size === 0) {
      // A new part, on the section that has the other one (a cover before it then stays clean), else on the first section.
      const other: Kind = kind === 'header' ? 'footer' : 'header';
      const section = sections.find((s) => references(s, other).some((r) => r.getAttribute('w:type') !== 'first')) ?? sections[0];
      let n = 1;
      while (zip.getEntry(`word/${kind}${n}.xml`)) n++;
      let id = 1;
      while (rels.includes(`Id="rId${id}"`)) id++;
      rels = rels.replace('</Relationships>', `<Relationship Id="rId${id}" Type="${R}/${kind}" Target="${kind}${n}.xml"/></Relationships>`);
      types = types.replace('</Types>', `<Override PartName="/word/${kind}${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/></Types>`);
      const ref = dom.createElementNS(W, `w:${kind}Reference`);
      ref.setAttribute('w:type', 'default');
      ref.setAttributeNS(R, 'r:id', `rId${id}`);
      section.insertBefore(ref, section.firstChild);
      parts.set(`word/${kind}${n}.xml`, textWidth(section));
    }
    for (const [part, width] of parts) {
      const before = zip.getEntry(part) ? zip.readAsText(part) : '';
      if (/\bPAGE\b/.test(before)) numbered = true;
      if (/<w:drawing\b|<w:pict\b|<w:tbl\b/.test(before)) notes.push(`The guide's ${styleId} replaced a ${kind} that held a picture or a table.`);
      const xml = partXml(kind, paragraph(spec, styleId, tabsOfStyle, width, values));
      if (zip.getEntry(part)) zip.updateFile(part, Buffer.from(xml, 'utf8'));
      else zip.addFile(part, Buffer.from(xml, 'utf8'));
    }
  }
  if (numbered && !usesPage(guide.header) && !usesPage(guide.footer)) {
    notes.push('The template numbered the pages, and the header and footer of the guide do not. Add {page} to a Header or Footer key to keep the page numbers.');
  }
  if (usesPages(guide.header) || usesPages(guide.footer)) ensureEndBookmark(dom);
  zip.updateFile('word/document.xml', Buffer.from(new XMLSerializer().serializeToString(dom), 'utf8'));
  zip.updateFile(relsPath, Buffer.from(rels, 'utf8'));
  zip.updateFile('[Content_Types].xml', Buffer.from(types, 'utf8'));
  return [...new Set(notes)];
}
