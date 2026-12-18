import { appendRunText } from '../ooxml/paragraph-text';
import { createWordElement } from '../ooxml/ns';
import { toError } from '../errors';
import { DocumentAST, Node } from '../ast';
import { linkColourOf, linkUnderlineOf } from './link-colour';
import { DocxParser } from '../parser';
import { BaseOperation, findNode } from './base';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { assertNoXxe } from '../ooxml/xxe-guard';
import {
  allocateNextBookmarkId,
  allocateSafeHyperlinkRId,
} from '../manipulators/relationships';
import { relationshipsRoot, createRelationshipElement } from '../ooxml/relationships-dom';

/**
 * Refuses a name that Word would not keep. Word turns a space into `_`, cuts a name after 40 characters, and keeps one bookmark of two with one
 * name, wherever in the document they are (names differ by more than their case).
 */
function assertBookmarkName(name: string, body: Document, ast: DocumentAST, parser?: DocxParser): void {
  if (!/^[\p{L}\p{N}_]{1,40}$/u.test(name)) {
    throw toError('E_VALIDATION', `bookmark name '${name.slice(0, 60)}' is not one that Word keeps`, 'use letters, digits and _ only, at most 40 characters.');
  }
  const wanted = name.toLowerCase();
  const has = (root: Document | Element): boolean => Array.from(root.getElementsByTagName('w:bookmarkStart')).some((el) => (el.getAttribute('w:name') ?? '').toLowerCase() === wanted);
  const places: string[] = [];
  if (has(body)) places.push('the body');
  if (Object.values(ast.headers ?? {}).some((h) => h.xml && has(h.xml))) places.push('a header');
  if (Object.values(ast.footers ?? {}).some((f) => f.xml && has(f.xml))) places.push('a footer');
  const zip = parser?.getZipAdapter();
  if (zip) {
    for (const [part, place] of [['word/footnotes.xml', 'a footnote'], ['word/endnotes.xml', 'an endnote']] as const) {
      if (zip.hasFile(part) && has(new DOMParser().parseFromString(zip.readText(part), 'text/xml') as unknown as Document)) places.push(place);
    }
  }
  if (places.length > 0) throw toError('E_VALIDATION', `the document already has a bookmark '${name}' in ${places[0]}, and Word keeps one of the two`, 'use another name.');
}

export const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

/** Puts an empty bookmark at the start of the first paragraph of the block, or at the end of its last one. */
function markPoint(node: Node, at: 'start' | 'end', start: Element, end: Element): void {
  const block = node.xml as Element;
  const paragraphs = block.tagName === 'w:p' ? [block] : Array.from(block.getElementsByTagName('w:p'));
  const paragraph = at === 'start' ? paragraphs[0] : paragraphs[paragraphs.length - 1];
  if (!paragraph) throw toError('E_VALIDATION', `'${node.id}' has no paragraph to hold a bookmark.`, 'Target a paragraph or a table.');
  if (at === 'end') {
    paragraph.appendChild(start);
    paragraph.appendChild(end);
    return;
  }
  const properties = Array.from(paragraph.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).tagName === 'w:pPr');
  const first = properties ? properties.nextSibling : paragraph.firstChild;
  paragraph.insertBefore(start, first);
  paragraph.insertBefore(end, first);
}

/**
 * Add a link to a web address, or a bookmark (`action: 'hyperlink'` or `'bookmark'`). `target` is the node, `url` the address, and `bookmarkName` the bookmark.
 */
export interface HyperlinkOperation extends BaseOperation {
  action: 'hyperlink' | 'bookmark';
  operation?: 'insert';
  target: string; // anchor node ID
  text?: string;
  url?: string;       // For external hyperlinks
  bookmarkName?: string; // For internal bookmark anchors
  name?: string; // Alias of bookmarkName (bookmark only; bookmarkName wins)
  /** Bookmark only: mark the start or the end of the block, holding none of its text. */
  at?: 'start' | 'end';
}

export function executeHyperlink(op: HyperlinkOperation, ast: DocumentAST, parser?: DocxParser): void {
  const targetNode: Node | undefined = findNode(ast, op.target);

  if (!targetNode) throw new Error(`Target node '${op.target}' not found`);

  if (op.action === 'hyperlink' && (targetNode.xml as Element).tagName !== 'w:p') {
    throw toError(
      'E_VALIDATION',
      `hyperlink applies to paragraph text, but '${op.target}' is a ${targetNode.type} node.`,
      "Target a paragraph id (see inspect_document)."
    );
  }

  const doc = targetNode.xml.ownerDocument;
  if (!doc) throw new Error("Document not found on target node");

  if (op.action === 'bookmark') {
    // OX-12 owning-batch fix: the old path hardcoded w:id="0" on EVERY
    // bookmark, so any two bookmarks shared an id (Word requires unique ids
    // per bookmarkStart/bookmarkEnd; the start/end of ONE pair share their
    // id by spec). Allocate via the monotonic allocator (scan max + process
    // high-water reservation, so even two pre-insert allocations diverge).
    // The allocator's floor is 1 on a bookmark-free document; 0 was the
    // bypass's hardcoded value, so reserve past it here to prove the bypass
    // is gone (no w:id 0 is ever minted by this path).
    let bmId = allocateNextBookmarkId(doc);
    if (bmId <= 0) bmId = allocateNextBookmarkId(doc);
    // Default name derives from the unique id (Date.now() names collided
    // within the same millisecond); an explicit name is kept as given.
    // `name` is the alias the operation schema accepts; bookmarkName wins.
    const bName = String(op.bookmarkName || op.name || `bm_${bmId}`);
    assertBookmarkName(bName, doc, ast, parser);

    const bmStart = createWordElement(doc, 'w:bookmarkStart');
    bmStart.setAttribute('w:id', String(bmId));
    bmStart.setAttribute('w:name', bName);

    const bmEnd = createWordElement(doc, 'w:bookmarkEnd');
    bmEnd.setAttribute('w:id', String(bmId));

    if (op.at !== undefined) {
      markPoint(targetNode, op.at, bmStart, bmEnd);
    } else {
      // DEFECT-01 (ECMA-376 §17.3.1.22): w:pPr must be the first child of w:p.
      // Inserting bookmarkStart as firstChild before an existing pPr violates
      // the schema (validator: unexpected pPr). Insert after pPr when present.
      // Only the paragraph's own w:pPr counts. getElementsByTagName also finds the w:pPr of a
      // paragraph inside a text box or drawing in one of its runs, and that one is not a child
      // of this paragraph, so inserting next to it fails with "child not in parent".
      const pPrEl = Array.from(targetNode.xml.childNodes).find(
        (n): n is Element => n.nodeType === 1 && (n as Element).tagName === 'w:pPr'
      );
      if (pPrEl?.nextSibling) {
        targetNode.xml.insertBefore(bmStart, pPrEl.nextSibling);
      } else if (pPrEl) {
        targetNode.xml.appendChild(bmStart);
      } else {
        targetNode.xml.insertBefore(bmStart, targetNode.xml.firstChild);
      }
      targetNode.xml.appendChild(bmEnd);
    }
    targetNode.version += 1;
    return;
  }

  // B-4 internal hyperlink: bookmarkName means "jump within this document".
  // Emits <w:hyperlink w:anchor="..." w:history="1"> with the standard styled
  // run and NO External relationship (the old path always minted one, so an
  // internal link validated as an external URL and never jumped).
  // Precedence note: when BOTH url and bookmarkName are present, bookmarkName
  // (internal) wins and url is ignored — never mints an External rel for a
  // bookmark jump. Pass exactly one of the two to avoid ambiguity.
  const bookmarkName = op.bookmarkName as string | undefined;
  if (bookmarkName) {
    const text = op.text || bookmarkName;
    const hyperlink = createWordElement(doc, 'w:hyperlink');
    hyperlink.setAttribute('w:anchor', bookmarkName);
    hyperlink.setAttribute('w:history', '1');

    const run = createWordElement(doc, 'w:r');
    const rPr = createWordElement(doc, 'w:rPr');
    const color = createWordElement(doc, 'w:color');
    color.setAttribute('w:val', linkColourOf(parser));
    const underline = createWordElement(doc, 'w:u');
    underline.setAttribute('w:val', linkUnderlineOf(parser));

    rPr.appendChild(color);
    rPr.appendChild(underline);
    run.appendChild(rPr);
    appendRunText(run, text);

    hyperlink.appendChild(run);
    targetNode.xml.appendChild(hyperlink);
    targetNode.version += 1;
    return;
  }

  // External Hyperlink — OX-12 owning-batch fix: the old path minted
  // `rId_link_${Date.now()}` straight to the zip (two same-ms hyperlinks
  // shared one Relationship Id, and ast.relationships never learned about
  // either, so later allocator passes could reuse them). Now: canonical rIdN
  // via the atomic allocator (AST-aware + process-wide reservation), written
  // to ast.relationships BEFORE the zip so every later pass (explicit
  const rawUrl = op.url || 'https://example.com';
  const text = op.text || rawUrl;

  // P0-11: Validate external URL schemes. tel:/sms: are legit call/message
  // links; scheme-less URLs (relative paths, #fragment anchors) pass through
  // as relative targets. javascript:/data:/vbscript:/file: still throw.
  const ALLOWED_SCHEMES = new Set(['http:', 'https:', 'mailto:', 'ftp:', 'tel:', 'sms:']);
  let scheme = '';
  let hasScheme = false;
  const schemeMatch = /^([a-zA-Z][a-zA-Z0-9+.-]*):/.exec(rawUrl.trim());
  if (schemeMatch) {
    scheme = schemeMatch[1].toLowerCase() + ':';
    hasScheme = true;
  } else {
    try {
      const parsed = new URL(rawUrl);
      scheme = parsed.protocol.toLowerCase();
      hasScheme = true;
    } catch {
      // No parseable scheme: relative URL (./page, /abs/path, #anchor, ?q=1).
      scheme = '';
      hasScheme = false;
    }
  }

  if (hasScheme && !ALLOWED_SCHEMES.has(scheme)) {
    throw new Error(
      `E_VALIDATION: Invalid hyperlink URL scheme '${scheme}'. Remedy: Hyperlink URL must use http, https, mailto, or ftp scheme (tel, sms, and relative URLs also accepted)`
    );
  }

  const url = rawUrl;
  const relId = allocateSafeHyperlinkRId(ast);
  ast.relationships[relId] = {
    type: HYPERLINK_REL_TYPE,
    target: url,
    targetMode: 'External',
  };

  // 1. Register relationship in word/_rels/document.xml.rels
  if (parser) {
    const zipAdapter = parser.getZipAdapter();
    const relsPath = 'word/_rels/document.xml.rels';
    if (zipAdapter.hasFile(relsPath)) {
      const relsRaw = zipAdapter.readText(relsPath);
      assertNoXxe(relsRaw, relsPath);
      const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
      const relsEl = relationshipsRoot(relsDoc);
      if (relsEl) {
        const rel = createRelationshipElement(relsDoc);
        rel.setAttribute('Id', relId);
        rel.setAttribute('Type', HYPERLINK_REL_TYPE);
        rel.setAttribute('Target', url);
        rel.setAttribute('TargetMode', 'External');
        relsEl.appendChild(rel);
        zipAdapter.writeText(relsPath, new XMLSerializer().serializeToString(relsDoc));
      }
    }
  }

  // 2. Create <w:hyperlink r:id="..."> element in document.xml
  const hyperlink = createWordElement(doc, 'w:hyperlink');
  hyperlink.setAttribute('r:id', relId);
  hyperlink.setAttribute('w:history', '1');

  const run = createWordElement(doc, 'w:r');
  const rPr = createWordElement(doc, 'w:rPr');
  const color = createWordElement(doc, 'w:color');
  color.setAttribute('w:val', linkColourOf(parser));
  const underline = createWordElement(doc, 'w:u');
  underline.setAttribute('w:val', linkUnderlineOf(parser));

  rPr.appendChild(color);
  rPr.appendChild(underline);
  run.appendChild(rPr);
  appendRunText(run, text);

  hyperlink.appendChild(run);
  targetNode.xml.appendChild(hyperlink);
  targetNode.version += 1;
}
