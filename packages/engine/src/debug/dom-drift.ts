/**
 * DOM drift study (branch study/dom-drift only; never merged as is). M8.1 of the DOM plan.
 *
 * With ASTRA_DRIFT_DIR set to a folder, the engine compares its block list with a fresh read of the same document after
 * every single operation (`op`), after the whole call (`end`) and after a rewind (`rewound`). It records; it never throws
 * and never changes the result.
 */
import fs from 'node:fs';
import path from 'node:path';
import { XMLSerializer } from '@xmldom/xmldom';
import { AdmZip } from '../adm-zip-safe';
import type { DocumentAST, Node } from '../ast';
import { DocxParser } from '../parser';

export type DriftPhase = 'op' | 'end' | 'rewound';
export type DriftBefore = Map<Element, { version: number; xml: string }>;

interface Finding {
  kind: 'missing' | 'extra' | 'order' | 'fresh-count' | 'field' | 'unversioned' | 'section-count' | 'section-members' | 'page-setup' | 'parts' | 'check-error';
  field?: string;
  blockType?: string;
  versionMoved?: boolean;
  example?: string;
}

/** Above this many blocks only the first operations of a call are checked: each check reads the whole package again. */
const LARGE = 400;
const OPS_CHECKED_WHEN_LARGE = 5;
const TOO_LARGE = 4000;

const serializer = new XMLSerializer();
const serialize = (element: Element): string => serializer.serializeToString(element as never);
const liveNodes = (ast: DocumentAST): Node[] => ast.sections.flatMap((section) => section.nodes);

export function driftEnabled(): boolean {
  return Boolean(process.env.ASTRA_DRIFT_DIR);
}

export function driftBefore(ast: DocumentAST, opIndex = 0): DriftBefore | null {
  if (!driftEnabled()) return null;
  const nodes = liveNodes(ast);
  if (nodes.length > TOO_LARGE || (nodes.length > LARGE && opIndex >= OPS_CHECKED_WHEN_LARGE)) return null;
  try {
    return new Map(nodes.filter((n) => n.xml).map((n) => [n.xml as Element, { version: n.version, xml: serialize(n.xml as Element) }]));
  } catch {
    return null;
  }
}

/** The blocks of the body as the reader lists them: w:p and w:tbl, also inside content controls and custom XML. */
function bodyBlocks(body: Element): Element[] {
  const out: Element[] = [];
  const walk = (element: Element): void => {
    for (let child = element.firstChild as Element | null; child; child = child.nextSibling as Element | null) {
      if (child.nodeType !== 1) continue;
      if (child.tagName === 'w:p' || child.tagName === 'w:tbl') out.push(child);
      else if (child.tagName === 'w:sdt') {
        const content = Array.from(child.childNodes).find((c) => (c as Element).tagName === 'w:sdtContent') as Element | undefined;
        walk(content ?? child);
      } else if (child.tagName === 'w:customXml') walk(child);
    }
  };
  walk(body);
  return out;
}

/** Stable text of a value; an absent value, `false`, `''` and an empty list read the same. */
function stable(value: unknown): string {
  if (value === undefined || value === null || value === false || value === '') return '';
  if (Array.isArray(value)) return value.length === 0 ? '' : `[${value.map(stable).join(',')}]`;
  // An XML node holds its parent: it reads as its own XML, without the ids of the session.
  if (typeof value === 'object' && typeof (value as { nodeType?: unknown }).nodeType === 'number') {
    return serialize(value as Element).replace(/ (?:data-astra-id|xmlns(?::\w+)?)="[^"]*"/g, '');
  }
  if (typeof value === 'object') {
    const record = value as Record<string, unknown>;
    return `{${Object.keys(record).sort().filter((k) => stable(record[k]) !== '').map((k) => `${k}:${stable(record[k])}`).join(',')}}`;
  }
  return JSON.stringify(value);
}

const FIELDS = ['text', 'namedStyle', 'callout', 'chartData', 'categories', 'series', 'chartType', 'tableDimensions'];

function freshRead(ast: DocumentAST, parser: DocxParser): DocumentAST {
  const zip = parser.getZipAdapter();
  const copy = new AdmZip();
  for (const name of zip.entryNames!()) {
    const bytes = zip.readBuffer!(name);
    if (bytes) copy.addFile(name, bytes);
  }
  const put = (name: string, text: string): void => {
    if (copy.getEntry(name)) copy.updateFile(name, Buffer.from(text, 'utf8'));
    else copy.addFile(name, Buffer.from(text, 'utf8'));
  };
  put('word/document.xml', parser.readDocumentXml());
  const styles = parser.getStylesDom();
  if (styles) put('word/styles.xml', serialize(styles as unknown as Element));
  // A save writes list definitions and relationships from the model: write them into the copy the same way.
  const written = new DocxParser(copy.toBuffer(), { allowMacros: true }) as unknown as {
    syncNumberingToZip(a: DocumentAST): void;
    syncNumberingRelAndContentTypeBare(a: DocumentAST): void;
    syncRelationshipsToZip(a: DocumentAST): void;
    zip: { toBuffer(): Buffer };
  };
  written.syncNumberingToZip(ast);
  written.syncNumberingRelAndContentTypeBare(ast);
  written.syncRelationshipsToZip(ast);
  return new DocxParser(written.zip.toBuffer(), { allowMacros: true }).readAST();
}

function compare(ast: DocumentAST, parser: DocxParser, before: DriftBefore | null): Finding[] {
  const findings: Finding[] = [];
  const nodes = liveNodes(ast).filter((n) => n.xml);
  const body = parser.getDocumentDom().getElementsByTagName('w:body')[0] as unknown as Element;
  const blocks = bodyBlocks(body);
  const place = new Map(blocks.map((b, i) => [b, i]));
  const inModel = new Set(nodes.map((n) => n.xml as Element));
  for (const block of blocks) if (!inModel.has(block)) findings.push({ kind: 'missing', blockType: block.tagName });
  for (const node of nodes) if (!place.has(node.xml as Element)) findings.push({ kind: 'extra', blockType: node.type });
  const places = nodes.map((n) => place.get(n.xml as Element)).filter((i): i is number => i !== undefined);
  if (places.some((p, i) => i > 0 && p < places[i - 1])) findings.push({ kind: 'order' });

  if (before) {
    for (const node of nodes) {
      const was = before.get(node.xml as Element);
      if (was && was.version === node.version && serialize(node.xml as Element) !== was.xml) { const now = serialize(node.xml as Element); let at = 0; while (now[at] === was.xml[at]) at++; findings.push({ kind: 'unversioned', blockType: node.type, example: `was ${was.xml.slice(Math.max(0, at - 160), at + 160)} NOW ${now.slice(Math.max(0, at - 160), at + 160)}` }); }
    }
  }

  const fresh = freshRead(ast, parser);
  const freshNodes = liveNodes(fresh);
  if (freshNodes.length !== blocks.length) {
    findings.push({ kind: 'fresh-count', example: `body ${blocks.length}, fresh read ${freshNodes.length}` });
    return findings;
  }
  for (const node of nodes) {
    const at = place.get(node.xml as Element);
    if (at === undefined) continue;
    const other = freshNodes[at];
    const was = before?.get(node.xml as Element);
    const versionMoved = !was || was.version !== node.version;
    const differ = (field: string, live: unknown, read: unknown): void => {
      const a = stable(live);
      const b = stable(read);
      if (a !== b) findings.push({ kind: 'field', field, blockType: other.type, versionMoved, example: `${a.slice(0, 60)} | ${b.slice(0, 60)}`, xml: serialize(node.xml as Element).slice(0, 900), freshXml: serialize(other.xml as Element) === serialize(node.xml as Element) ? 'same' : serialize(other.xml as Element).slice(0, 900) } as never);
    };
    differ('type', node.type, other.type);
    differ('checksum', node.checksum, other.checksum);
    const live = node.metadata as unknown as Record<string, unknown>;
    const read = other.metadata as unknown as Record<string, unknown>;
    const keys = new Set([...FIELDS, ...Object.keys(live), ...Object.keys(read)]);
    for (const key of keys) differ(`metadata.${key}`, live[key], read[key]);
  }

  if (fresh.sections.length !== ast.sections.length) {
    findings.push({ kind: 'section-count', example: `model ${ast.sections.length}, fresh read ${fresh.sections.length}` });
  } else {
    let start = 0;
    ast.sections.forEach((section, i) => {
      const count = fresh.sections[i].nodes.length;
      const members = section.nodes.map((n) => place.get(n.xml as Element));
      if (members.length !== count || members.some((m, j) => m !== start + j)) findings.push({ kind: 'section-members' });
      start += count;
      const a = stable(section.pageSetup);
      const b = stable(fresh.sections[i].pageSetup);
      if (a !== b) findings.push({ kind: 'page-setup', example: `${a.slice(0, 80)} | ${b.slice(0, 80)}` });
    });
  }

  const parts = (from: DocumentAST): Record<string, unknown> => ({
    headers: from.headers,
    footers: from.footers,
    headerText: from.metadata.headerText,
    footerText: from.metadata.footerText,
    sectPrFlags: from.sectPrFlags,
  });
  const liveParts = parts(ast);
  const readParts = parts(fresh);
  for (const key of Object.keys(liveParts)) {
    const a = stable(liveParts[key]);
    const b = stable(readParts[key]);
    if (a !== b) findings.push({ kind: 'parts', field: key, example: `${a.slice(0, 60)} | ${b.slice(0, 60)}` });
  }
  return findings;
}

export function checkDrift(args: { phase: DriftPhase; op: unknown; ast: DocumentAST; parser: DocxParser | undefined; before: DriftBefore | null }): void {
  const dir = process.env.ASTRA_DRIFT_DIR;
  if (!dir || !args.parser) return;
  if (args.phase === 'op' && !args.before) return;
  const blocks = liveNodes(args.ast).length;
  if (blocks > TOO_LARGE) return;
  const op = args.op as { action?: string; operation?: string; type?: string } | null;
  const name = op ? [op.action, op.operation ?? (op.action === 'insert' ? op.type : undefined)].filter(Boolean).join('.') : '';
  let findings: Finding[];
  try {
    findings = compare(args.ast, args.parser, args.before);
  } catch (error) {
    findings = [{ kind: 'check-error', example: String((error as Error)?.message ?? error).slice(0, 120) }];
  }
  // One line for each different finding of this check, with how many blocks showed it.
  const grouped = new Map<string, Finding & { count: number }>();
  for (const f of findings) {
    const key = `${f.kind}|${f.field}|${f.blockType}|${f.versionMoved}`;
    const had = grouped.get(key);
    if (had) had.count += 1;
    else grouped.set(key, { ...f, count: 1 });
  }
  const test = (globalThis as { __astraDriftTest?: string }).__astraDriftTest ?? `pid:${process.pid}`;
  try {
    fs.mkdirSync(dir, { recursive: true });
    fs.appendFileSync(path.join(dir, `drift-${process.pid}.jsonl`), JSON.stringify({ test, phase: args.phase, op: name, blocks, findings: [...grouped.values()] }) + '\n');
  } catch {
    /* never fail the call */
  }
}
