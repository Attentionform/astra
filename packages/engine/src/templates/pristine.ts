import AdmZip from '../adm-zip-safe';
import { DOMParser } from '../ooxml/dom-parser';
import { findRegion, findSlot, hashNodes } from '../compose/template-canonical';
import { buildTemplate } from './index';
import type { PageSetup } from './lib';

/** The hashes of the placeholder body and the title slot that a template has when it is new on a page. */
export interface PristineHashes {
  region: string;
  slots: Record<string, string>;
}

/** The hashes of the placeholder body and the title slots of a main document part; null when it has no placeholder body. */
function hashesOfDocument(xml: string): PristineHashes | null {
  const body = new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:body')[0];
  const region = body ? findRegion(body) : null;
  if (!region || region.nodes.length === 0) return null;
  const slots: Record<string, string> = {};
  const title = findSlot(body, 'title');
  if (title) slots.title = hashNodes(title.nodes);
  const subtitle = findSlot(body, 'subtitle');
  if (subtitle) slots.subtitle = hashNodes(subtitle.nodes);
  return { region: hashNodes(region.nodes), slots };
}

/**
 * A style guide changes how the body of a new document looks, so the body no longer matches the stock one. Its hashes are written after the
 * template name (`name@version:h=region,title,subtitle`), so that compose still sees a body that nobody has touched.
 */
export function stampMadeHashes(zip: AdmZip): void {
  if (!zip.getEntry('docProps/custom.xml')) return;
  const hashes = hashesOfDocument(zip.readAsText('word/document.xml'));
  if (!hashes) return;
  const custom = zip.readAsText('docProps/custom.xml');
  const stamped = custom.replace(/(\bname="AstraTemplate"[^>]*>\s*<vt:lpwstr>[a-z0-9-]+@\d+)(<\/vt:lpwstr>)/, (_all, before: string, after: string) => `${before}:h=${hashes.region},${hashes.slots.title ?? '-'},${hashes.slots.subtitle ?? '-'}${after}`);
  zip.updateFile('docProps/custom.xml', Buffer.from(stamped, 'utf8'));
}

const cache = new Map<string, PristineHashes | null>();

/**
 * Builds a template for a page and measures it. The compose shortcut compares a document's body with this, so a document is recognised as
 * untouched whatever its paper and margins are: the body of a template follows its page, and the hash follows with it. Null for a template
 * with no placeholder body (blank). The result is a pure function of the arguments, so it is cached.
 */
export function pristineHashes(template: string, page: PageSetup): PristineHashes | null {
  const key = `${template}|${page.width}|${page.height}|${page.top}|${page.bottom}|${page.left}|${page.right}|${page.header}|${page.footer}|${page.gutter ?? 0}|${page.gutterAtTop ? 1 : 0}`;
  const hit = cache.get(key);
  if (hit !== undefined) return hit;
  const result = hashesOfDocument(new AdmZip(buildTemplate(template, page)).readAsText('word/document.xml'));
  cache.set(key, result);
  return result;
}
