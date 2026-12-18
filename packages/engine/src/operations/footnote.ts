import { characterOf, runText } from '../ooxml/paragraph-text';
import { toError } from '../errors';
import { takeRevisionId } from '../ooxml/revision-ids';
import { renumberSplitRuns } from '../ooxml/run-model';
import { createWordElement } from '../ooxml/ns';
import { appendMarkdownRuns } from './insert';
import { DocumentAST, Node } from '../ast';
import { upsertSectPrChild } from '../parser';
import { DocxParser, DocxZipAdapter } from '../parser';
import { BaseOperation, findNode } from './base';
import { XMLSerializer } from '@xmldom/xmldom';
import { DOMParser } from '../ooxml/dom-parser';
import { allocateSafeHyperlinkRId } from '../manipulators/relationships';
import { assertNoXxe } from '../ooxml/xxe-guard';
import { SETTINGS_CHILD_ORDER } from '../ooxml/schema-order';
import { relationshipsRoot, relationshipElements, createRelationshipElement } from '../ooxml/relationships-dom';
import { labelNoteMark } from './reference';

/** The text of a note after its mark: one plain run, or the runs of inline Markdown with links that belong to the notes part. */
function appendNoteText(doc: Document, p: Element, op: FootnoteOperation | EndnoteOperation, part: 'footnotes' | 'endnotes', ast: DocumentAST, parser: DocxParser | undefined): void {
  const marks = op.params?.mdText === true || op.markdown === true;
  const run = createWordElement(doc, 'w:r');
  const t = createWordElement(doc, 'w:t');
  t.setAttribute('xml:space', 'preserve');
  t.textContent = marks ? ' ' : ` ${op.text}`;
  run.appendChild(t);
  p.appendChild(run);
  if (!marks) return;
  appendMarkdownRuns(doc, p, op.text, {
    markdown: true,
    math: true,
    ast,
    parser,
    addLink: (url) => {
      if (!parser) return '';
      const zip = parser.getZipAdapter();
      const relsPath = `word/_rels/${part}.xml.rels`;
      const raw = zip.hasFile(relsPath) ? zip.readText(relsPath) : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
      assertNoXxe(raw, relsPath);
      const rels = new DOMParser().parseFromString(raw, 'text/xml');
      const root = relationshipsRoot(rels);
      if (!root) return '';
      const id = allocateSafeHyperlinkRId(ast);
      const rel = createRelationshipElement(rels);
      rel.setAttribute('Id', id);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink');
      rel.setAttribute('Target', url);
      rel.setAttribute('TargetMode', 'External');
      root.appendChild(rel);
      zip.writeText(relsPath, new XMLSerializer().serializeToString(rels));
      const notes = doc.documentElement;
      if (notes && !notes.getAttribute('xmlns:r')) notes.setAttribute('xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
      return id;
    },
  });
}

/**
 * Add a footnote (`action: 'footnote'`). `anchor` is the paragraph that gets the mark, `text` is the note, and `offset` is the character position in the paragraph where the mark goes. Without `offset` it goes at the end.
 */
export interface FootnoteOperation extends BaseOperation {
  action: 'footnote';
  operation?: 'insert';
  anchor: string;
  text: string;
  /** Read `text` as inline Markdown with `\\(formulas\\)`, as a table cell does. Without it the text is written as typed. */
  markdown?: boolean;
  /** Set by compose: the text is inline Markdown. */
  params?: { mdText?: boolean };
  id?: string;
  /** The number that the first note of the document takes; the later ones count on. It is a setting of the document. */
  startAt?: number;
  offset?: number;
  /** A name that references can cite the footnote by. */
  label?: string;
  /** A mark of your own instead of the next number, such as *, † or a. */
  mark?: string;
}

/**
 * Add an endnote (`action: 'endnote'`). `anchor` is the paragraph that gets the mark, `text` is the note, and `offset` is the character position in the paragraph where the mark goes. Without `offset` it goes at the end.
 */
export interface EndnoteOperation extends BaseOperation {
  action: 'endnote';
  operation?: 'insert';
  anchor: string;
  text: string;
  /** Read `text` as inline Markdown with `\\(formulas\\)`, as a table cell does. Without it the text is written as typed. */
  markdown?: boolean;
  /** Set by compose: the text is inline Markdown. */
  params?: { mdText?: boolean };
  id?: string;
  /** The number that the first note of the document takes; the later ones count on. It is a setting of the document. */
  startAt?: number;
  offset?: number;
  /** A mark of your own instead of the next number. */
  mark?: string;
}

const SETTINGS_PART = 'word/settings.xml';
const SETTINGS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const SETTINGS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';

// Relative order only: unknown tags sort last and keep their positions.
function settingsOrderOf(tag: string): number {
  const idx = SETTINGS_CHILD_ORDER.indexOf(tag);
  return idx === -1 ? SETTINGS_CHILD_ORDER.length : idx;
}

/** Direct element child of the settings root with the given qualified tag. */
function findSettingsChild(root: Element, tag: string): Element | null {
  const all = findAllSettingsChildren(root, tag);
  return all.length > 0 ? all[0] : null;
}

/** Direct element children of the settings root with the given qualified tag. */
function findAllSettingsChildren(root: Element, tag: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType === 1 && (child as Element).tagName === tag) out.push(child as Element);
  }
  return out;
}

/**
 * Duplicate direct siblings (two <w:footnotePr> under one <w:settings>) are a
 * known Word-repair artifact and invalid OOXML. Normalize to a single child
 * before staging: keep the first direct child (children preserved), drop the
 * rest. Runs on the staged in-memory doc only — the zip is untouched until
 * the write phase commits. A property nested anywhere other than a direct
 * child is genuinely ambiguous and still fails closed in the caller.
 */
function dedupeSettingsChildren(root: Element, tag: string): void {
  const dups = findAllSettingsChildren(root, tag);
  for (let i = 1; i < dups.length; i++) {
    root.removeChild(dups[i]);
  }
}

/**
 * Returns the existing direct child or creates it at the schema-correct
 * position (before the first existing child that sorts after it).
 * An existing child found out of order is moved to its correct slot
 * (same node, children preserved) so footnotePr always precedes endnotePr
 * and both precede compat.
 */
function upsertSettingsChild(root: Element, doc: Document, tag: string): Element {
  const existing = findSettingsChild(root, tag);
  if (existing) {
    // Reposition when out of order: detach then fall through to ordered insert.
    let outOfOrder = false;
    const rank = settingsOrderOf(tag);
    for (let i = 0; i < root.childNodes.length; i++) {
      const child = root.childNodes[i];
      if (child.nodeType !== 1) continue;
      if (child === existing) break;
      if (settingsOrderOf((child as Element).tagName) > rank) {
        outOfOrder = true;
        break;
      }
    }
    // Also out of order when an earlier-ranked sibling follows it.
    if (!outOfOrder) {
      let seen = false;
      for (let i = 0; i < root.childNodes.length; i++) {
        const child = root.childNodes[i];
        if (child.nodeType !== 1) continue;
        if (child === existing) {
          seen = true;
          continue;
        }
        if (seen && settingsOrderOf((child as Element).tagName) < rank) {
          outOfOrder = true;
          break;
        }
      }
    }
    if (!outOfOrder) return existing;
    root.removeChild(existing);
    const target = settingsOrderOf(tag);
    for (let i = 0; i < root.childNodes.length; i++) {
      const child = root.childNodes[i];
      if (child.nodeType !== 1) continue;
      if (settingsOrderOf((child as Element).tagName) > target) {
        root.insertBefore(existing, child);
        return existing;
      }
    }
    root.appendChild(existing);
    return existing;
  }
  const created = createWordElement(doc, tag);
  const target = settingsOrderOf(tag);
  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType !== 1) continue;
    if (settingsOrderOf((child as Element).tagName) > target) {
      root.insertBefore(created, child);
      return created;
    }
  }
  root.appendChild(created);
  return created;
}

/**
 * Fail-closed settings parse: empty input, missing root, parse warnings /
 * errors, and non-w:settings roots all throw with a remedy instead of
 * crashing on undefined or emitting duplicate elements.
 */
function parseSettingsFailClosed(raw: string): Document {
  if (typeof raw !== 'string' || raw.trim() === '') {
    throw new Error(
      `Note settings update failed for ${SETTINGS_PART}: settings part is present but empty. ` +
        `Remedy: delete word/settings.xml from the package (it will be recreated) ` +
        `or restore word/settings.xml from a clean copy of the file, then retry the insert.`
    );
  }
  assertNoXxe(raw, SETTINGS_PART);
  let issue = '';
  const doc = new DOMParser({
    errorHandler: {
      warning(msg: string) {
        if (!issue) issue = String(msg).slice(0, 200);
      },
      error(msg: string) {
        if (!issue) issue = String(msg).slice(0, 200);
      },
      fatalError(msg: string) {
        if (!issue) issue = String(msg).slice(0, 200);
      },
    },
  }).parseFromString(raw, 'text/xml') as unknown as Document | undefined;
  if (issue || !doc || !doc.documentElement) {
    throw new Error(
      `Note settings update failed for ${SETTINGS_PART}: settings XML cannot be parsed safely` +
        (issue ? ` (${issue})` : ' (unparseable)') +
        `. Remedy: restore word/settings.xml from a clean copy of the file, then retry the insert.`
    );
  }
  const root = doc.documentElement as unknown as Element;
  if (root.tagName !== 'w:settings') {
    throw new Error(
      `Note settings update failed for ${SETTINGS_PART}: unexpected root <${root.tagName || '(none)'}> ` +
        `(expected <w:settings>). Remedy: restore word/settings.xml from a clean copy of the file, ` +
        `then retry the insert.`
    );
  }
  return doc;
}

// Note inserts need word/settings.xml to carry both note property elements
// so readers place footnotes and endnotes correctly. Files without a
// settings part (or with one missing these elements) leave endnotes adrift,
// so both the footnote and endnote paths create or patch the part here.
// Loud on failure: the caller gets an error with a fix instead of a
// silently broken package.
function ensureFootnoteEndnoteSettings(zipAdapter: DocxZipAdapter, ast: DocumentAST): void {
  // Atomicity strategy: validate before mutate. Every part update (settings,
  // content types, rels) is parsed and staged in memory first; the zip and
  // ast.relationships are only touched after all stages validate, so a
  // staging failure leaves the package and the AST untouched. The final
  // write phase snapshots originals and restores them if an in-memory write
  // ever throws (not expected to fail, best-effort safety net).
  // Boundary (honest): this helper covers the settings registration only.
  // The caller stages its own note part (footnotes/endnotes XML plus its
  // content-type/rels registration) the same way and appends the
  // document.xml reference run only after every zip write commits, so a
  // staging failure also leaves the anchor paragraph clean. The adapter has
  // no delete, so new-part creation is ordered last: a commit throw restores
  // overwritten parts and the new part never lands half-registered.
  try {
    // Stage 1: settings payload.
    let settingsDoc: Document;
    if (zipAdapter.hasFile(SETTINGS_PART)) {
      settingsDoc = parseSettingsFailClosed(zipAdapter.readText(SETTINGS_PART));
    } else {
      settingsDoc = new DOMParser().parseFromString(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>',
        'text/xml'
      );
    }
    const root = settingsDoc.documentElement as unknown as Element;

    // Duplicate direct siblings normalize to one here (staged doc only);
    // a property nested elsewhere stays a fail-closed corrupt-part error below.
    dedupeSettingsChildren(root, 'w:footnotePr');
    dedupeSettingsChildren(root, 'w:endnotePr');

    // A note property nested somewhere other than a direct settings child
    // signals a corrupt part: adding a direct one would duplicate the
    // element, so fail closed instead of guessing.
    for (const tag of ['w:footnotePr', 'w:endnotePr']) {
      const nested = root.getElementsByTagName(tag);
      if (nested.length > 0 && !findSettingsChild(root, tag)) {
        throw new Error(
          `Note settings update failed for ${SETTINGS_PART}: <${tag}> exists but is not a ` +
            `direct child of <w:settings> (corrupt part). ` +
            `Remedy: restore word/settings.xml from a clean copy of the file, then retry the insert.`
        );
      }
    }

    const footnotePr = upsertSettingsChild(root, settingsDoc, 'w:footnotePr');
    const endnotePr = upsertSettingsChild(root, settingsDoc, 'w:endnotePr');
    // Numbering runs once per document: declare continuous restart for both
    // note kinds when the file does not already choose. Additive only — an
    // explicit eachSect/eachPage choice is preserved. numRestart is the last of
    // (pos, numFmt, numStart, numRestart), but those four lead the separator
    // references (w:footnote / w:endnote) that Word writes at the end of the
    // property, so it goes before the first reference, not at the very end.
    for (const pr of [footnotePr, endnotePr]) {
      if (pr.getElementsByTagName('w:numRestart').length === 0) {
        const numRestart = createWordElement(settingsDoc, 'w:numRestart');
        numRestart.setAttribute('w:val', 'continuous');
        const firstSeparatorRef =
          Array.from(pr.childNodes).find(n => n.nodeType === 1 && ((n as Element).localName === 'footnote' || (n as Element).localName === 'endnote')) ?? null;
        pr.insertBefore(numRestart, firstSeparatorRef);
      }
    }
    // Endnotes collect at the end of the document. pos leads the property
    // children in schema order (pos, numFmt, numStart, numRestart), so insert
    // it before any existing child: appending after a pre-existing numFmt
    // fails schema validation.
    if (endnotePr.getElementsByTagName('w:pos').length === 0) {
      const pos = createWordElement(settingsDoc, 'w:pos');
      pos.setAttribute('w:val', 'docEnd');
      const firstEl = Array.from(endnotePr.childNodes).find(n => n.nodeType === 1) ?? null;
      endnotePr.insertBefore(pos, firstEl);
    }
    const stagedSettings = new XMLSerializer().serializeToString(settingsDoc);
    if (!stagedSettings || !stagedSettings.includes('w:footnotePr') || !stagedSettings.includes('w:endnotePr')) {
      throw new Error(
        `Note settings update failed for ${SETTINGS_PART}: staged payload lost a note property. ` +
          `Remedy: restore word/settings.xml from a clean copy of the file, then retry the insert.`
      );
    }

    // Stage 2: [Content_Types].xml payload (only when registration is missing).
    const ctPath = '[Content_Types].xml';
    let stagedCt: string | null = null;
    if (zipAdapter.hasFile(ctPath)) {
      const ctRaw = zipAdapter.readText(ctPath);
      assertNoXxe(ctRaw, ctPath);
      const ctDoc = new DOMParser().parseFromString(ctRaw, 'text/xml');
      const typesEl = ctDoc.getElementsByTagName('Types')[0];
      if (typesEl) {
        const overrides = typesEl.getElementsByTagName('Override');
        let covered = false;
        for (let i = 0; i < overrides.length; i++) {
          if ((overrides[i] as Element).getAttribute('PartName') === '/word/settings.xml') {
            covered = true;
            break;
          }
        }
        if (!covered) {
          const override = ctDoc.createElement('Override');
          override.setAttribute('PartName', '/word/settings.xml');
          override.setAttribute('ContentType', SETTINGS_CONTENT_TYPE);
          typesEl.appendChild(override);
          stagedCt = new XMLSerializer().serializeToString(ctDoc);
        }
      }
    }

    // Stage 3: document rels payload + reservation (AST untouched until write phase).
    const relsPath = 'word/_rels/document.xml.rels';
    let stagedRels: string | null = null;
    let stagedRId: string | null = null;
    if (zipAdapter.hasFile(relsPath)) {
      const relsRaw = zipAdapter.readText(relsPath);
      assertNoXxe(relsRaw, relsPath);
      const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
      const relsEl = relationshipsRoot(relsDoc);
      if (relsEl) {
        const rels = relationshipElements(relsEl);
        let covered = false;
        for (let i = 0; i < rels.length; i++) {
          const el = rels[i] as Element;
          if (el.getAttribute('Type') === SETTINGS_REL_TYPE || el.getAttribute('Target') === 'settings.xml') {
            covered = true;
            break;
          }
        }
        if (!covered) {
          stagedRId = allocateSafeHyperlinkRId(ast);
          const rel = createRelationshipElement(relsDoc);
          rel.setAttribute('Id', stagedRId);
          rel.setAttribute('Type', SETTINGS_REL_TYPE);
          rel.setAttribute('Target', 'settings.xml');
          relsEl.appendChild(rel);
          stagedRels = new XMLSerializer().serializeToString(relsDoc);
        }
      }
    }

    // Write phase: all stages validated, now commit.
    const pending: Array<{ path: string; content: string }> = [{ path: SETTINGS_PART, content: stagedSettings }];
    if (stagedCt !== null) pending.push({ path: ctPath, content: stagedCt });
    if (stagedRels !== null) pending.push({ path: relsPath, content: stagedRels });
    const originals = new Map<string, string | null>();
    for (const p of pending) {
      originals.set(p.path, zipAdapter.hasFile(p.path) ? zipAdapter.readText(p.path) : null);
    }
    const hadRelKey = stagedRId !== null && Object.prototype.hasOwnProperty.call(ast.relationships, stagedRId);
    try {
      for (const p of pending) zipAdapter.writeText(p.path, p.content);
      if (stagedRId !== null) {
        ast.relationships[stagedRId] = {
          type: SETTINGS_REL_TYPE,
          target: 'settings.xml',
          targetMode: 'Internal',
        };
      }
    } catch (writeErr) {
      for (const [p, orig] of originals) {
        try {
          if (orig !== null) zipAdapter.writeText(p, orig);
        } catch {
          /* best-effort restore */
        }
      }
      if (stagedRId !== null && !hadRelKey) delete ast.relationships[stagedRId];
      const detail = writeErr instanceof Error ? writeErr.message : String(writeErr);
      throw new Error(
        `Note settings update failed for ${SETTINGS_PART}: commit failed (${detail}); ` +
          `original parts restored where possible. ` +
          `Remedy: restore word/settings.xml, [Content_Types].xml and word/_rels/document.xml.rels ` +
          `from a clean copy of the file, then retry the insert.`
      );
    }
  } catch (e) {
    if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
    if (e instanceof Error && e.message.startsWith('Note settings update failed')) throw e;
    const detail = e instanceof Error ? e.message : String(e);
    throw new Error(
      `Note settings update failed for ${SETTINGS_PART}: ${detail}. ` +
        `Remedy: restore word/settings.xml, [Content_Types].xml and word/_rels/document.xml.rels ` +
        `from a clean copy of the file, then retry the insert.`
    );
  }
}

function ensureNoteStyles(parser: DocxParser | undefined, kind: 'Footnote' | 'Endnote'): void {
  if (!parser) return;
  const stylesDom = parser.getStylesDom();
  if (!stylesDom) return;

  const root = stylesDom.documentElement;
  if (!root) return;

  const wNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const existingStyles = [
    ...Array.from(root.getElementsByTagName('w:style')),
    ...Array.from(root.getElementsByTagNameNS(wNs, 'style')),
  ];
  const seen = new Set<Element>();
  const existingIds = new Set<string>();
  for (const s of existingStyles) {
    if (seen.has(s)) continue;
    seen.add(s);
    const id = s.getAttribute('w:styleId') || s.getAttribute('styleId') || s.getAttributeNS(wNs, 'styleId') || '';
    if (id) existingIds.add(id);
  }

  const textStyleId = `${kind}Text`;
  const refStyleId = `${kind}Reference`;
  const textNameVal = kind === 'Footnote' ? 'footnote text' : 'endnote text';
  const refNameVal = kind === 'Footnote' ? 'footnote reference' : 'endnote reference';

  if (!existingIds.has(textStyleId)) {
    const styleEl = createWordElement(stylesDom, 'w:style');
    styleEl.setAttribute('w:type', 'paragraph');
    styleEl.setAttribute('w:styleId', textStyleId);

    const nameEl = createWordElement(stylesDom, 'w:name');
    nameEl.setAttribute('w:val', textNameVal);
    styleEl.appendChild(nameEl);

    const basedOnEl = createWordElement(stylesDom, 'w:basedOn');
    basedOnEl.setAttribute('w:val', 'Normal');
    styleEl.appendChild(basedOnEl);

    const uiPriorityEl = createWordElement(stylesDom, 'w:uiPriority');
    uiPriorityEl.setAttribute('w:val', '99');
    styleEl.appendChild(uiPriorityEl);

    const unhideEl = createWordElement(stylesDom, 'w:unhideWhenUsed');
    styleEl.appendChild(unhideEl);

    const pPrEl = createWordElement(stylesDom, 'w:pPr');
    const spacingEl = createWordElement(stylesDom, 'w:spacing');
    spacingEl.setAttribute('w:after', '0');
    spacingEl.setAttribute('w:line', '240');
    spacingEl.setAttribute('w:lineRule', 'auto');
    pPrEl.appendChild(spacingEl);
    styleEl.appendChild(pPrEl);

    const rPrEl = createWordElement(stylesDom, 'w:rPr');
    const szEl = createWordElement(stylesDom, 'w:sz');
    szEl.setAttribute('w:val', '20');
    rPrEl.appendChild(szEl);
    const szCsEl = createWordElement(stylesDom, 'w:szCs');
    szCsEl.setAttribute('w:val', '20');
    rPrEl.appendChild(szCsEl);
    styleEl.appendChild(rPrEl);

    root.appendChild(styleEl);
    existingIds.add(textStyleId);
  }

  if (!existingIds.has(refStyleId)) {
    const styleEl = createWordElement(stylesDom, 'w:style');
    styleEl.setAttribute('w:type', 'character');
    styleEl.setAttribute('w:styleId', refStyleId);

    const nameEl = createWordElement(stylesDom, 'w:name');
    nameEl.setAttribute('w:val', refNameVal);
    styleEl.appendChild(nameEl);

    const uiPriorityEl = createWordElement(stylesDom, 'w:uiPriority');
    uiPriorityEl.setAttribute('w:val', '99');
    styleEl.appendChild(uiPriorityEl);

    const unhideEl = createWordElement(stylesDom, 'w:unhideWhenUsed');
    styleEl.appendChild(unhideEl);

    const rPrEl = createWordElement(stylesDom, 'w:rPr');
    const vertAlignEl = createWordElement(stylesDom, 'w:vertAlign');
    vertAlignEl.setAttribute('w:val', 'superscript');
    rPrEl.appendChild(vertAlignEl);
    styleEl.appendChild(rPrEl);

    root.appendChild(styleEl);
    existingIds.add(refStyleId);
  }
}

interface LeafRun {
  run: Element;
  parent: Element;
  text: string;
  start: number;
  end: number;
}

function collectLeafRuns(pEl: Element): LeafRun[] {
  const result: LeafRun[] = [];
  let cum = 0;

  function walk(node: Element) {
    const kids = node.childNodes;
    for (let i = 0; i < kids.length; i++) {
      const child = kids[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      // Offsets count the text as it reads, so deleted content is not part of them.
      if (el.tagName === 'w:pPr' || el.tagName === 'w:del' || el.tagName === 'w:moveFrom') continue;
      if (el.tagName === 'w:r') {
        const text = runText(el);
        const start = cum;
        const end = cum + text.length;
        result.push({ run: el, parent: node, text, start, end });
        cum = end;
      } else {
        walk(el);
      }
    }
  }

  walk(pEl);
  return result;
}

function splitRunAt(doc: Document, runEl: Element, cut: number, nextId: () => number): { left: Element; right: Element } {
  const left = createWordElement(doc, 'w:r');
  const right = createWordElement(doc, 'w:r');

  const kids = Array.from(runEl.childNodes);
  for (const kid of kids) {
    if (kid.nodeType === 1 && (kid as Element).tagName === 'w:rPr') {
      left.appendChild(kid.cloneNode(true));
      right.appendChild(kid.cloneNode(true));
      break;
    }
  }

  let textAcc = 0;
  for (const kid of kids) {
    if (kid.nodeType !== 1) continue;
    const el = kid as Element;
    if (el.tagName === 'w:rPr') continue;

    if (el.tagName === 'w:t') {
      const fullText = el.textContent || '';
      const tLen = fullText.length;
      const tStart = textAcc;
      const tEnd = textAcc + tLen;
      textAcc = tEnd;

      if (cut <= tStart) {
        const tRight = createWordElement(doc, 'w:t');
        tRight.setAttribute('xml:space', 'preserve');
        tRight.textContent = fullText;
        right.appendChild(tRight);
      } else if (cut >= tEnd) {
        const tLeft = createWordElement(doc, 'w:t');
        tLeft.setAttribute('xml:space', 'preserve');
        tLeft.textContent = fullText;
        left.appendChild(tLeft);
      } else {
        const splitIndex = cut - tStart;
        const leftStr = fullText.slice(0, splitIndex);
        const rightStr = fullText.slice(splitIndex);

        if (leftStr.length > 0) {
          const tLeft = createWordElement(doc, 'w:t');
          tLeft.setAttribute('xml:space', 'preserve');
          tLeft.textContent = leftStr;
          left.appendChild(tLeft);
        }
        if (rightStr.length > 0) {
          const tRight = createWordElement(doc, 'w:t');
          tRight.setAttribute('xml:space', 'preserve');
          tRight.textContent = rightStr;
          right.appendChild(tRight);
        }
      }
    } else if (characterOf(el) !== null) {
      if (textAcc < cut) {
        left.appendChild(el.cloneNode(true));
      } else {
        right.appendChild(el.cloneNode(true));
      }
      textAcc += characterOf(el)!.length;
    } else {
      if (textAcc <= cut) {
        left.appendChild(el.cloneNode(true));
      } else {
        right.appendChild(el.cloneNode(true));
      }
    }
  }

  renumberSplitRuns([left, right], nextId);
  return { left, right };
}

function getTopChild(pEl: Element, node: Element): Element {
  let curr: Element = node;
  while (curr.parentNode && curr.parentNode !== pEl) {
    curr = curr.parentNode as Element;
  }
  return curr;
}

export function insertRunAtOffset(pEl: Element, runEl: Element, offset: number | undefined, nextId: () => number): void {
  if (offset === undefined || offset === null || offset < 0) {
    pEl.appendChild(runEl);
    return;
  }

  const runs = collectLeafRuns(pEl);
  const totalLen = runs.length > 0 ? runs[runs.length - 1].end : 0;

  if (offset > totalLen) {
    throw toError('E_VALIDATION', `offset ${offset} is past the end of the paragraph, which has ${totalLen} characters (a formula counts as none)`, 'give an offset inside the paragraph, or leave it out for the end.');
  }
  if (runs.length === 0 || offset === totalLen) {
    pEl.appendChild(runEl);
    return;
  }

  if (offset === 0) {
    const firstTextRun = runs.find((r) => r.end > 0);
    if (!firstTextRun) {
      pEl.appendChild(runEl);
      return;
    }
    const direct = getTopChild(pEl, firstTextRun.run);
    pEl.insertBefore(runEl, direct);
    return;
  }

  const target = runs.find((r) => r.end > offset);
  if (!target) {
    pEl.appendChild(runEl);
    return;
  }

  if (offset > target.start) {
    const cut = offset - target.start;
    const doc = pEl.ownerDocument || runEl.ownerDocument;
    const { left, right } = splitRunAt(doc, target.run, cut, nextId);
    target.parent.insertBefore(left, target.run);
    target.parent.insertBefore(runEl, target.run);
    target.parent.insertBefore(right, target.run);
    target.parent.removeChild(target.run);
  } else {
    // offset === target.start
    if (target.parent !== pEl && target.run === target.parent.firstChild) {
      const direct = getTopChild(pEl, target.run);
      pEl.insertBefore(runEl, direct);
    } else {
      target.parent.insertBefore(runEl, target.run);
    }
  }
}

/** The paragraph a note mark goes in: a paragraph of the body or of a table cell. */
/** The mark an author gave, or undefined for a numbered note. */
function ownMark(mark: unknown): string | undefined {
  if (mark === undefined || mark === null) return undefined;
  if (typeof mark !== 'string' || mark.trim() === '' || mark.length > 10 || /\s/.test(mark)) {
    throw toError('E_VALIDATION', `mark ${JSON.stringify(mark)} is not a note mark`, 'give up to 10 characters without spaces, such as "*" or "†", or leave mark out for a number.');
  }
  return mark;
}

function markText(doc: Document, mark: string): Element {
  const text = createWordElement(doc, 'w:t');
  text.textContent = mark;
  return text;
}

/** Makes a reference show `mark`, which stands after it in the same run. */
function takeMark(reference: Element, mark: string): void {
  reference.setAttribute('w:customMarkFollows', '1');
  reference.parentNode!.appendChild(markText(reference.ownerDocument as Document, mark));
}

function markParagraph(ast: DocumentAST, anchor: string, kind: 'footnote' | 'endnote'): Node {
  const node = findNode(ast, anchor);
  if (!node) throw new Error(`Anchor node '${anchor}' not found for ${kind} insertion`);
  if ((node.xml as Element).tagName === 'w:tbl') {
    throw toError('E_VALIDATION', `'${anchor}' is a table, and a ${kind} mark goes in a paragraph`, `anchor on a paragraph, or on a cell such as ${anchor}:r2c1.`);
  }
  return node;
}

/** Numbers the notes of one kind from `start`, in every section, as Word does for "apply to the whole document". */
function setNoteStart(parser: DocxParser | undefined, kind: 'footnote' | 'endnote', start: number | undefined): void {
  if (start === undefined) return;
  for (const sectPr of parser?.getSectPrElements() ?? []) {
    const pr = upsertSectPrChild(sectPr, `w:${kind}Pr`);
    let numStart = pr.getElementsByTagName('w:numStart')[0];
    if (!numStart) {
      numStart = createWordElement(sectPr.ownerDocument!, 'w:numStart');
      const after = Array.from(pr.getElementsByTagName('w:numRestart'))[0] ?? null;
      pr.insertBefore(numStart, after);
    }
    numStart.setAttribute('w:val', String(start));
  }
}

export function executeFootnote(op: FootnoteOperation, ast: DocumentAST, parser?: DocxParser): void {
  const targetNode = markParagraph(ast, op.anchor, 'footnote');

  const doc = targetNode.xml.ownerDocument;
  if (!doc) throw new Error("Document not found on anchor node");

  // P0-ENG-1: allocate max+1 across BOTH document.xml refs AND footnotes.xml
  // ids. Scanning doc refs only ignores pre-existing footnotes.xml entries
  // (e.g. T8 has zero in-doc refs but ids 1,2 in footnotes.xml) and mints a
  // duplicate w:id=1 → invalid OOXML. Scan both, take max+1.
  const existingFootnoteRefs = doc.getElementsByTagName('w:footnoteReference');
  let nextFootnoteId = 1;
  for (let i = 0; i < existingFootnoteRefs.length; i++) {
    const idVal = parseInt(existingFootnoteRefs[i].getAttribute('w:id') || '0', 10);
    if (idVal >= nextFootnoteId) nextFootnoteId = idVal + 1;
  }
  if (parser) {
    try {
      const zipAdapter = parser.getZipAdapter() as unknown as {
        hasFile: (p: string) => boolean;
        readText: (p: string) => string;
      };
      const footnotesPath = 'word/footnotes.xml';
      if (zipAdapter.hasFile(footnotesPath)) {
        const fnXml = zipAdapter.readText(footnotesPath);
        assertNoXxe(fnXml, footnotesPath);
        const fnDoc: Document = new DOMParser().parseFromString(fnXml, 'text/xml');
        const fnEls = fnDoc.getElementsByTagName('w:footnote');
        for (let i = 0; i < fnEls.length; i++) {
          const raw = (fnEls[i] as Element).getAttribute('w:id');
          if (raw == null || raw === '') continue;
          const n = parseInt(raw, 10);
          // Separator ids (-1, 0) never advance the allocator past 1.
          if (Number.isFinite(n) && n >= nextFootnoteId) nextFootnoteId = n + 1;
        }
      }
    } catch (e) {
      if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
      /* best-effort: doc-ref scan already ran; footnotes.xml scan is additive */
    }
  }

  // Build the superscript reference run detached. It joins the live
  // document DOM only after every zip write below has committed, so a
  // settings or part staging failure leaves the anchor paragraph clean
  // (no partial insert). The live DOM leads the zip bytes and rezip flushes
  // it, so appending earlier would leak a run on failure with no undo.
  const run = createWordElement(doc, 'w:r');
  const rPr = createWordElement(doc, 'w:rPr');
  const rStyle = createWordElement(doc, 'w:rStyle');
  rStyle.setAttribute('w:val', 'FootnoteReference');
  const vertAlign = createWordElement(doc, 'w:vertAlign');
  vertAlign.setAttribute('w:val', 'superscript');
  rPr.appendChild(rStyle);
  rPr.appendChild(vertAlign);
  run.appendChild(rPr);

  const footnoteRef = createWordElement(doc, 'w:footnoteReference');
  footnoteRef.setAttribute('w:id', String(nextFootnoteId));
  run.appendChild(footnoteRef);
  const mark = ownMark(op.mark);
  if (mark !== undefined) takeMark(footnoteRef, mark);

  // No package sync without a parser: in-memory DOM append only.
  if (!parser) {
    insertRunAtOffset(targetNode.xml, run, op.offset, () => takeRevisionId(ast));
  targetNode.version += 1;
    return;
  }

  // Settings first: throws on corrupt parts before any mutation, DOM clean.
  const zipAdapter = parser.getZipAdapter();
  ensureFootnoteEndnoteSettings(zipAdapter, ast);
  const footnotesPath = 'word/footnotes.xml';
  let footnotesDoc: Document;

  if (zipAdapter.hasFile(footnotesPath)) {
    const existingXml = zipAdapter.readText(footnotesPath);
    assertNoXxe(existingXml, footnotesPath);
    footnotesDoc = new DOMParser().parseFromString(existingXml, 'text/xml');
  } else {
    const baseXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:footnote w:type="separator" w:id="-1">
    <w:p><w:r><w:separator/></w:r></w:p>
  </w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0">
    <w:p><w:r><w:continuationSeparator/></w:r></w:p>
  </w:footnote>
</w:footnotes>`;
    footnotesDoc = new DOMParser().parseFromString(baseXml, 'text/xml');
  }

  // Add new footnote entry to the in-memory doc (still uncommitted).
  const footnotesRoot = footnotesDoc.getElementsByTagName('w:footnotes')[0] || footnotesDoc.documentElement;
  const newFn = createWordElement(footnotesDoc, 'w:footnote');
  newFn.setAttribute('w:id', String(nextFootnoteId));

  const p = createWordElement(footnotesDoc, 'w:p');
  const pPr = createWordElement(footnotesDoc, 'w:pPr');
  const pStyle = createWordElement(footnotesDoc, 'w:pStyle');
  pStyle.setAttribute('w:val', 'FootnoteText');
  pPr.appendChild(pStyle);
  p.appendChild(pPr);

  const refRun = createWordElement(footnotesDoc, 'w:r');
  const refRPr = createWordElement(footnotesDoc, 'w:rPr');
  const refStyle = createWordElement(footnotesDoc, 'w:rStyle');
  refStyle.setAttribute('w:val', 'FootnoteReference');
  const refVert = createWordElement(footnotesDoc, 'w:vertAlign');
  refVert.setAttribute('w:val', 'superscript');
  refRPr.appendChild(refStyle);
  refRPr.appendChild(refVert);
  refRun.appendChild(refRPr);
  refRun.appendChild(mark === undefined ? createWordElement(footnotesDoc, 'w:footnoteRef') : markText(footnotesDoc, mark));
  p.appendChild(refRun);

  appendNoteText(footnotesDoc, p, op, 'footnotes', ast, parser);

  newFn.appendChild(p);
  footnotesRoot.appendChild(newFn);
  const stagedFootnotes = new XMLSerializer().serializeToString(footnotesDoc);
  if (!stagedFootnotes || !stagedFootnotes.includes(`w:id="${nextFootnoteId}"`)) {
    throw new Error(
      `Note settings update failed for ${footnotesPath}: staged payload lost the new entry. ` +
        `Remedy: restore word/footnotes.xml from a clean copy of the file, then retry the insert.`
    );
  }

  // Part registration staged in memory too (skipped when already covered,
  // so repeat inserts never duplicate the Override or Relationship).
  const ctPath = '[Content_Types].xml';
  let stagedCt: string | null = null;
  if (!zipAdapter.hasFile(footnotesPath) && zipAdapter.hasFile(ctPath)) {
    const ctRaw = zipAdapter.readText(ctPath);
    assertNoXxe(ctRaw, ctPath);
    const ctDoc = new DOMParser().parseFromString(ctRaw, 'text/xml');
    const typesEl = ctDoc.getElementsByTagName('Types')[0];
    if (typesEl) {
      const overrides = typesEl.getElementsByTagName('Override');
      let covered = false;
      for (let i = 0; i < overrides.length; i++) {
        if ((overrides[i] as Element).getAttribute('PartName') === '/word/footnotes.xml') {
          covered = true;
          break;
        }
      }
      if (!covered) {
        const override = ctDoc.createElement('Override');
        override.setAttribute('PartName', '/word/footnotes.xml');
        override.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml');
        typesEl.appendChild(override);
        stagedCt = new XMLSerializer().serializeToString(ctDoc);
      }
    }
  }

  const relsPath = 'word/_rels/document.xml.rels';
  let stagedRels: string | null = null;
  let stagedRId: string | null = null;
  if (!zipAdapter.hasFile(footnotesPath) && zipAdapter.hasFile(relsPath)) {
    const relsRaw = zipAdapter.readText(relsPath);
    assertNoXxe(relsRaw, relsPath);
    const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
    const relsEl = relationshipsRoot(relsDoc);
    if (relsEl) {
      const rels = relationshipElements(relsEl);
      let covered = false;
      for (let i = 0; i < rels.length; i++) {
        const el = rels[i] as Element;
        if (
          el.getAttribute('Type') === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes' ||
          el.getAttribute('Target') === 'footnotes.xml'
        ) {
          covered = true;
          break;
        }
      }
      if (!covered) {
        // Collision-safe rId: reuse the shared atomic allocator (canonical
        // rIdN + process-wide reservation across callers). Reserved here but
        // published to ast.relationships only on commit, so a failed commit
        // leaves the AST untouched.
        stagedRId = allocateSafeHyperlinkRId(ast);
        const rel = createRelationshipElement(relsDoc);
        rel.setAttribute('Id', stagedRId);
        rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes');
        rel.setAttribute('Target', 'footnotes.xml');
        relsEl.appendChild(rel);
        stagedRels = new XMLSerializer().serializeToString(relsDoc);
      }
    }
  }

  // Commit: payload last, so a throw restores the overwritten registrations
  // and the new part never lands half-registered. The adapter has no delete,
  // so ordering (overwrites first, new part last) is the safety mechanism;
  // a failure here leaves previously existing parts byte-identical.
  const pending: Array<{ path: string; content: string }> = [];
  if (stagedCt !== null) pending.push({ path: ctPath, content: stagedCt });
  if (stagedRels !== null) pending.push({ path: relsPath, content: stagedRels });
  pending.push({ path: footnotesPath, content: stagedFootnotes });
  const originals = new Map<string, string | null>();
  for (const item of pending) {
    originals.set(item.path, zipAdapter.hasFile(item.path) ? zipAdapter.readText(item.path) : null);
  }
  const hadRelKey = stagedRId !== null && Object.prototype.hasOwnProperty.call(ast.relationships, stagedRId);
  try {
    for (const item of pending) zipAdapter.writeText(item.path, item.content);
    if (stagedRId !== null) {
      ast.relationships[stagedRId] = {
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
        target: 'footnotes.xml',
        targetMode: 'Internal',
      };
    }
  } catch (writeErr) {
    for (const [entryPath, orig] of originals) {
      try {
        if (orig !== null) zipAdapter.writeText(entryPath, orig);
      } catch {
        /* best-effort restore */
      }
    }
    if (stagedRId !== null && !hadRelKey) delete ast.relationships[stagedRId];
    const detail = writeErr instanceof Error ? writeErr.message : String(writeErr);
    throw new Error(
      `Note settings update failed for ${footnotesPath}: commit failed (${detail}); ` +
        `original parts restored where possible. ` +
        `Remedy: restore word/footnotes.xml, [Content_Types].xml and word/_rels/document.xml.rels ` +
        `from a clean copy of the file, then retry the insert.`
    );
  }

  // All zip writes committed: now join the live DOM.
  ensureNoteStyles(parser, 'Footnote');
  insertRunAtOffset(targetNode.xml, run, op.offset, () => takeRevisionId(ast));
  if (op.label !== undefined && parser) labelNoteMark(run, op.label, parser);
  setNoteStart(parser, 'footnote', op.startAt);
  targetNode.version += 1;
}

export function executeEndnote(op: EndnoteOperation, ast: DocumentAST, parser?: DocxParser): void {
  const targetNode = markParagraph(ast, op.anchor, 'endnote');

  const doc = targetNode.xml.ownerDocument;
  if (!doc) throw new Error("Document not found on anchor node");

  // Mirror of the footnote max+1 allocator: scan BOTH document.xml
  // w:endnoteReference ids AND word/endnotes.xml w:endnote ids so a doc
  // with zero in-doc refs but pre-existing endnotes (e.g. T8 ids 1,2)
  // never re-mints a duplicate w:id → invalid OOXML.
  const existingEndnoteRefs = doc.getElementsByTagName('w:endnoteReference');
  let nextEndnoteId = 1;
  for (let i = 0; i < existingEndnoteRefs.length; i++) {
    const idVal = parseInt(existingEndnoteRefs[i].getAttribute('w:id') || '0', 10);
    if (idVal >= nextEndnoteId) nextEndnoteId = idVal + 1;
  }
  if (parser) {
    try {
      const zipAdapter = parser.getZipAdapter() as unknown as {
        hasFile: (p: string) => boolean;
        readText: (p: string) => string;
      };
      const endnotesPath = 'word/endnotes.xml';
      if (zipAdapter.hasFile(endnotesPath)) {
        const enXml = zipAdapter.readText(endnotesPath);
        assertNoXxe(enXml, endnotesPath);
        const enDoc: Document = new DOMParser().parseFromString(enXml, 'text/xml');
        const enEls = enDoc.getElementsByTagName('w:endnote');
        for (let i = 0; i < enEls.length; i++) {
          const raw = (enEls[i] as Element).getAttribute('w:id');
          if (raw == null || raw === '') continue;
          const n = parseInt(raw, 10);
          // Separator ids (-1, 0) never advance the allocator past 1.
          if (Number.isFinite(n) && n >= nextEndnoteId) nextEndnoteId = n + 1;
        }
      }
    } catch (e) {
      if (e instanceof Error && (/XXE|DTD|E_VALIDATION/.test(e.message))) throw e;
      /* best-effort: doc-ref scan already ran; endnotes.xml scan is additive */
    }
  }

  // Build the superscript reference run detached. It joins the live
  // document DOM only after every zip write below has committed, so a
  // settings or part staging failure leaves the anchor paragraph clean
  // (no partial insert). The live DOM leads the zip bytes and rezip flushes
  // it, so appending earlier would leak a run on failure with no undo.
  const run = createWordElement(doc, 'w:r');
  const rPr = createWordElement(doc, 'w:rPr');
  const rStyle = createWordElement(doc, 'w:rStyle');
  rStyle.setAttribute('w:val', 'EndnoteReference');
  const vertAlign = createWordElement(doc, 'w:vertAlign');
  vertAlign.setAttribute('w:val', 'superscript');
  rPr.appendChild(rStyle);
  rPr.appendChild(vertAlign);
  run.appendChild(rPr);

  const endnoteRef = createWordElement(doc, 'w:endnoteReference');
  endnoteRef.setAttribute('w:id', String(nextEndnoteId));
  run.appendChild(endnoteRef);
  const mark = ownMark(op.mark);
  if (mark !== undefined) takeMark(endnoteRef, mark);

  // No package sync without a parser: in-memory DOM append only.
  if (!parser) {
    insertRunAtOffset(targetNode.xml, run, op.offset, () => takeRevisionId(ast));
  targetNode.version += 1;
    return;
  }

  // Settings first: throws on corrupt parts before any mutation, DOM clean.
  const zipAdapter = parser.getZipAdapter();
  ensureFootnoteEndnoteSettings(zipAdapter, ast);
  const endnotesPath = 'word/endnotes.xml';
  let endnotesDoc: Document;

  if (zipAdapter.hasFile(endnotesPath)) {
    const existingXml = zipAdapter.readText(endnotesPath);
    assertNoXxe(existingXml, endnotesPath);
    endnotesDoc = new DOMParser().parseFromString(existingXml, 'text/xml');
  } else {
    const baseXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:endnote w:type="separator" w:id="-1">
    <w:p><w:r><w:separator/></w:r></w:p>
  </w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0">
    <w:p><w:r><w:continuationSeparator/></w:r></w:p>
  </w:endnote>
</w:endnotes>`;
    endnotesDoc = new DOMParser().parseFromString(baseXml, 'text/xml');
  }

  // Add new endnote entry to the in-memory doc (still uncommitted).
  const endnotesRoot = endnotesDoc.getElementsByTagName('w:endnotes')[0] || endnotesDoc.documentElement;
  const newEn = createWordElement(endnotesDoc, 'w:endnote');
  newEn.setAttribute('w:id', String(nextEndnoteId));

  const p = createWordElement(endnotesDoc, 'w:p');
  const pPr = createWordElement(endnotesDoc, 'w:pPr');
  const pStyle = createWordElement(endnotesDoc, 'w:pStyle');
  pStyle.setAttribute('w:val', 'EndnoteText');
  pPr.appendChild(pStyle);
  p.appendChild(pPr);

  const refRun = createWordElement(endnotesDoc, 'w:r');
  const refRPr = createWordElement(endnotesDoc, 'w:rPr');
  const refStyle = createWordElement(endnotesDoc, 'w:rStyle');
  refStyle.setAttribute('w:val', 'EndnoteReference');
  const refVert = createWordElement(endnotesDoc, 'w:vertAlign');
  refVert.setAttribute('w:val', 'superscript');
  refRPr.appendChild(refStyle);
  refRPr.appendChild(refVert);
  refRun.appendChild(refRPr);
  refRun.appendChild(mark === undefined ? createWordElement(endnotesDoc, 'w:endnoteRef') : markText(endnotesDoc, mark));
  p.appendChild(refRun);

  appendNoteText(endnotesDoc, p, op, 'endnotes', ast, parser);

  newEn.appendChild(p);
  endnotesRoot.appendChild(newEn);
  const stagedEndnotes = new XMLSerializer().serializeToString(endnotesDoc);
  if (!stagedEndnotes || !stagedEndnotes.includes(`w:id="${nextEndnoteId}"`)) {
    throw new Error(
      `Note settings update failed for ${endnotesPath}: staged payload lost the new entry. ` +
        `Remedy: restore word/endnotes.xml from a clean copy of the file, then retry the insert.`
    );
  }

  // Part registration staged in memory too (skipped when already covered,
  // so repeat inserts never duplicate the Override or Relationship).
  const ctPath = '[Content_Types].xml';
  let stagedCt: string | null = null;
  if (!zipAdapter.hasFile(endnotesPath) && zipAdapter.hasFile(ctPath)) {
    const ctRaw = zipAdapter.readText(ctPath);
    assertNoXxe(ctRaw, ctPath);
    const ctDoc = new DOMParser().parseFromString(ctRaw, 'text/xml');
    const typesEl = ctDoc.getElementsByTagName('Types')[0];
    if (typesEl) {
      const overrides = typesEl.getElementsByTagName('Override');
      let covered = false;
      for (let i = 0; i < overrides.length; i++) {
        if ((overrides[i] as Element).getAttribute('PartName') === '/word/endnotes.xml') {
          covered = true;
          break;
        }
      }
      if (!covered) {
        const override = ctDoc.createElement('Override');
        override.setAttribute('PartName', '/word/endnotes.xml');
        override.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml');
        typesEl.appendChild(override);
        stagedCt = new XMLSerializer().serializeToString(ctDoc);
      }
    }
  }

  const relsPath = 'word/_rels/document.xml.rels';
  let stagedRels: string | null = null;
  let stagedRId: string | null = null;
  if (!zipAdapter.hasFile(endnotesPath) && zipAdapter.hasFile(relsPath)) {
    const relsRaw = zipAdapter.readText(relsPath);
    assertNoXxe(relsRaw, relsPath);
    const relsDoc = new DOMParser().parseFromString(relsRaw, 'text/xml');
    const relsEl = relationshipsRoot(relsDoc);
    if (relsEl) {
      const rels = relationshipElements(relsEl);
      let covered = false;
      for (let i = 0; i < rels.length; i++) {
        const el = rels[i] as Element;
        if (
          el.getAttribute('Type') === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes' ||
          el.getAttribute('Target') === 'endnotes.xml'
        ) {
          covered = true;
          break;
        }
      }
      if (!covered) {
        // Collision-safe rId: reuse the shared atomic allocator (canonical
        // rIdN + process-wide reservation across callers). Reserved here but
        // published to ast.relationships only on commit, so a failed commit
        // leaves the AST untouched.
        stagedRId = allocateSafeHyperlinkRId(ast);
        const rel = createRelationshipElement(relsDoc);
        rel.setAttribute('Id', stagedRId);
        rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes');
        rel.setAttribute('Target', 'endnotes.xml');
        relsEl.appendChild(rel);
        stagedRels = new XMLSerializer().serializeToString(relsDoc);
      }
    }
  }

  // Commit: payload last, so a throw restores the overwritten registrations
  // and the new part never lands half-registered. The adapter has no delete,
  // so ordering (overwrites first, new part last) is the safety mechanism;
  // a failure here leaves previously existing parts byte-identical.
  const pending: Array<{ path: string; content: string }> = [];
  if (stagedCt !== null) pending.push({ path: ctPath, content: stagedCt });
  if (stagedRels !== null) pending.push({ path: relsPath, content: stagedRels });
  pending.push({ path: endnotesPath, content: stagedEndnotes });
  const originals = new Map<string, string | null>();
  for (const item of pending) {
    originals.set(item.path, zipAdapter.hasFile(item.path) ? zipAdapter.readText(item.path) : null);
  }
  const hadRelKey = stagedRId !== null && Object.prototype.hasOwnProperty.call(ast.relationships, stagedRId);
  try {
    for (const item of pending) zipAdapter.writeText(item.path, item.content);
    if (stagedRId !== null) {
      ast.relationships[stagedRId] = {
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
        target: 'endnotes.xml',
        targetMode: 'Internal',
      };
    }
  } catch (writeErr) {
    for (const [entryPath, orig] of originals) {
      try {
        if (orig !== null) zipAdapter.writeText(entryPath, orig);
      } catch {
        /* best-effort restore */
      }
    }
    if (stagedRId !== null && !hadRelKey) delete ast.relationships[stagedRId];
    const detail = writeErr instanceof Error ? writeErr.message : String(writeErr);
    throw new Error(
      `Note settings update failed for ${endnotesPath}: commit failed (${detail}); ` +
        `original parts restored where possible. ` +
        `Remedy: restore word/endnotes.xml, [Content_Types].xml and word/_rels/document.xml.rels ` +
        `from a clean copy of the file, then retry the insert.`
    );
  }

  // All zip writes committed: now join the live DOM.
  ensureNoteStyles(parser, 'Endnote');
  insertRunAtOffset(targetNode.xml, run, op.offset, () => takeRevisionId(ast));
  setNoteStart(parser, 'endnote', op.startAt);
  targetNode.version += 1;
}
