/**
 * What saving must leave as it found it, and what a written part must declare.
 *
 * Saving repairs markup the schema does not allow. Two of its rules also change markup that is already valid: it
 * puts row properties in one order (the schema accepts any), and it writes w:type on cell margins that omit it
 * (the attribute is optional). Those two apply only to markup ASTra itself writes, never to what the file held.
 */

/** Names an element by its children, marking those that carry no w:type. */
export function authoredKey(container: Element): string {
  let key = container.tagName;
  for (let child = container.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    key += ` ${el.tagName}`;
    if (key.startsWith('w:trPr')) continue;
    if (!el.getAttribute('w:type')) key += '~';
  }
  return key;
}

/** Row-property children that the schema requires last, in this order. */
const ROW_TAIL = ['w:ins', 'w:del', 'w:trPrChange'];

function validRowOrder(names: string[]): boolean {
  let last = -1;
  for (const name of names) {
    const rank = ROW_TAIL.indexOf(name);
    if (rank < 0 ? last >= 0 : rank <= last) return false;
    if (rank >= 0) last = rank;
  }
  return true;
}

/** Records the valid markup a loaded part holds that saving would otherwise rewrite. */
export function collectAuthoredMarkup(doc: Document, into: Set<string>): void {
  for (const tag of ['w:trPr', 'w:tcMar', 'w:tblCellMar']) {
    const found = doc.getElementsByTagName(tag);
    for (let i = 0; i < found.length; i++) {
      const container = found[i] as unknown as Element;
      const key = authoredKey(container);
      if (tag === 'w:trPr' && !validRowOrder(key.split(' ').slice(1))) continue;
      into.add(key);
    }
  }
}

/** Removes the session-only node ids from serialized XML, looking inside tags only. */
export function withoutSessionIds(xml: string): string {
  return xml.replace(/<[^<>]*\sdata-astra-id="[^<>]*>/g, (tag) => tag.replace(/\sdata-astra-id="[^"]*"/g, ''));
}

const EXTENSIONS: Readonly<Record<string, string>> = {
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16: 'http://schemas.microsoft.com/office/word/2018/wordml',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16du: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
  w16sdtdh: 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
  w16sdtfl: 'http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock',
  w16se: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
};
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Declares, on the root element, every Word extension namespace the part uses and lists it in mc:Ignorable, so a
 * consumer that does not know the extension can skip it (Office 2007 refuses the part otherwise). Only the root
 * start tag is edited. A part that needs nothing is returned unchanged.
 *
 * The `r:` prefix of links and pictures is declared too when the root lacks it: a valid file may leave it out, and the
 * attributes an edit writes would then make the part unreadable.
 */
export function declareIgnorableExtensions(xml: string): string {
  // Comments, CDATA, processing instructions and the doctype are blanked (same length), so that only markup is read: a prefix in text or a comment is not a use.
  const markup = xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>/g, (m) => ' '.repeat(m.length));
  const startTag = /<([A-Za-z_][^\s/>=]*)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*\/?>/g;
  const extension = /^(w14|w15|w16cex|w16cid|w16du|w16sdtdh|w16sdtfl|w16se|w16|wp14):/;
  const used = new Set<string>();
  let root: { 0: string; index: number } | null = null;
  let usesRelationships = false;
  for (let m = startTag.exec(markup); m; m = startTag.exec(markup)) {
    root ??= { 0: xml.slice(m.index, m.index + m[0].length), index: m.index };
    const element = extension.exec(m[1]);
    if (element) used.add(element[1]);
    for (const attribute of m[2].matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)) {
      const prefixed = extension.exec(attribute[1]);
      if (prefixed) used.add(prefixed[1]);
      if (attribute[1].startsWith('r:')) usesRelationships = true;
    }
  }
  if (!root) return xml;
  const tag = root[0];
  const relationships = usesRelationships && !/\sxmlns:r\s*=/.test(tag) ? ` xmlns:r="${R}"` : '';
  const declaredR = relationships ? tag.replace(/\s*(\/?>)$/, `${relationships}$1`) : tag;
  const withR = (next: string): string => xml.slice(0, root!.index) + next + xml.slice(root!.index + tag.length);
  if (used.size === 0) return relationships ? withR(declaredR) : xml;

  const ignorable = /\smc:Ignorable\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(tag);
  const listed = new Set((ignorable?.[1] ?? ignorable?.[2] ?? '').split(/\s+/).filter(Boolean));
  const missing = [...used].filter((prefix) => !listed.has(prefix)).sort();
  const undeclared = [...used].filter((prefix) => !new RegExp(`\\sxmlns:${prefix}\\s*=`).test(tag)).sort();
  if (missing.length === 0 && undeclared.length === 0) return relationships ? withR(declaredR) : xml;

  let added = relationships + undeclared.map((prefix) => ` xmlns:${prefix}="${EXTENSIONS[prefix]}"`).join('');
  if (!/\sxmlns:mc\s*=/.test(tag)) added += ` xmlns:mc="${MC}"`;
  const value = [...listed, ...missing].join(' ');
  let next = ignorable ? tag.replace(ignorable[0], ` mc:Ignorable="${value}"`) : tag;
  const attributes = ignorable ? added : `${added} mc:Ignorable="${value}"`;
  next = next.replace(/\s*(\/?>)$/, `${attributes}$1`);
  return withR(next);
}
