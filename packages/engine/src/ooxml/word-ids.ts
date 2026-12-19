import { elementsNamed } from './elements-named';
import { isValidParaId, W14_NS, XMLNS_NS } from '../parser/para-ids';
import { generateValidParaId } from './schema-order';

// Word renews every paragraph id of a document when one paragraph, table row or drawing, in any part, lacks its id:
// w14:paraId on w:p and w:tr, wp14:anchorId and wp14:editId on wp:inline and wp:anchor. Ids an agent kept are then dead.

const WP14_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
/** What Word writes as the text id of a paragraph or row it does not compare. */
const TEXT_ID = '77777777';

const mint = (seed: string, used: Set<string>): string => {
  let attempt = 0;
  let id = generateValidParaId(seed, attempt);
  while (used.has(id)) id = generateValidParaId(seed, ++attempt);
  used.add(id);
  return id;
};

/**
 * The paragraph id of the copy that a tracked move leaves at the old place. It is made from the id of the moved paragraph, so that
 * rejecting the move, also in a reopened file, can tell a move that ASTra wrote and give the paragraph its id back.
 */
export const movedFromId = (paraId: string): string => generateValidParaId(`moved-from:${paraId}`, 0);

const elements = (dom: Document, ...tags: string[]): Element[] => tags.flatMap((tag) => elementsNamed(dom, tag));

/** A prefix is declared once, on the root, not again on every element that gets an attribute. */
const declare = (dom: Document, prefix: string, namespace: string): void => {
  const root = dom.documentElement;
  if (root && !root.hasAttribute(`xmlns:${prefix}`)) root.setAttributeNS(XMLNS_NS, `xmlns:${prefix}`, namespace);
};

/**
 * Gives every paragraph, row and drawing of the document that lacks an id one that nothing else uses. A row that repeats the id of an
 * earlier row, as a copy of it does, gets a new one; paragraphs keep what they have. The same document gets the same ids.
 */
export function stampWordIds(dom: Document): void {
  const paragraphs = elements(dom, 'w:p');
  const rows = elements(dom, 'w:tr');
  const drawings = elements(dom, 'wp:inline', 'wp:anchor');
  const used = new Set<string>();
  for (const paragraph of paragraphs) {
    const id = paragraph.getAttribute('w14:paraId');
    if (id) used.add(id.toUpperCase());
  }
  const rowsSeen = new Set<string>();
  const unnamedRows: Element[] = [];
  for (const row of rows) {
    const id = row.getAttribute('w14:paraId')?.toUpperCase();
    if (id && isValidParaId(id) && !rowsSeen.has(id)) {
      rowsSeen.add(id);
      used.add(id);
    } else {
      unnamedRows.push(row);
    }
  }
  // An id Word would not accept is no id: a reopened file mints another, so the live document does the same.
  const unnamedParagraphs = paragraphs.filter((paragraph) => !isValidParaId(paragraph.getAttribute('w14:paraId') ?? ''));
  const unnamedDrawings = drawings.filter((drawing) => !drawing.getAttribute('wp14:anchorId') || !drawing.getAttribute('wp14:editId'));
  if (unnamedRows.length + unnamedParagraphs.length > 0) declare(dom, 'w14', W14_NS);
  for (const [kind, list] of [['row', unnamedRows], ['paragraph', unnamedParagraphs]] as const) {
    list.forEach((element, index) => {
      element.setAttributeNS(W14_NS, 'w14:paraId', mint(`${kind}_${index}_${element.textContent ?? ''}`, used));
      element.setAttributeNS(W14_NS, 'w14:textId', TEXT_ID);
    });
  }
  if (unnamedDrawings.length === 0) return;
  declare(dom, 'wp14', WP14_NS);
  for (const drawing of drawings) {
    for (const name of ['wp14:anchorId', 'wp14:editId']) {
      const id = drawing.getAttribute(name);
      if (id) used.add(id.toUpperCase());
    }
  }
  unnamedDrawings.forEach((drawing, index) => {
    if (!drawing.getAttribute('wp14:anchorId')) drawing.setAttributeNS(WP14_NS, 'wp14:anchorId', mint(`anchor_${index}`, used));
    if (!drawing.getAttribute('wp14:editId')) drawing.setAttributeNS(WP14_NS, 'wp14:editId', mint(`edit_${index}`, used));
  });
}

/**
 * The same for the rows and drawings of a part that is held as text, such as a header (its paragraphs get their ids with the part).
 * `used` holds the ids of the whole package and takes the new ones. The caller declares the namespaces on the root.
 */
export function stampWordIdsInXml(xml: string, part: string, used: Set<string>): string {
  let index = 0;
  return xml.replace(/<(w:tr|wp:inline|wp:anchor)(?=[\s/>])[^>]*>/g, (tag, name: string) => {
    index++;
    const seed = `${part}_${index}`;
    let added = '';
    if (name === 'w:tr') {
      if (!/\sw14:paraId\s*=/.test(tag)) added = ` w14:paraId="${mint(`row_${seed}`, used)}" w14:textId="${TEXT_ID}"`;
    } else {
      if (!/\swp14:anchorId\s*=/.test(tag)) added += ` wp14:anchorId="${mint(`anchor_${seed}`, used)}"`;
      if (!/\swp14:editId\s*=/.test(tag)) added += ` wp14:editId="${mint(`edit_${seed}`, used)}"`;
    }
    return added ? `<${name}${added}${tag.slice(name.length + 1)}` : tag;
  });
}
