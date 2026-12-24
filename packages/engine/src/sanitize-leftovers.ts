/**
 * What a package carries beside its pages: stored data that no control shows, printer settings, a mail-merge source with its password,
 * comments in the XML, the paths pictures were inserted from. And what is left that only the author can decide about.
 */
import { resolvePartName } from './ooxml/prune-unused-parts';

type Parts = Map<string, Buffer>;

const RELATIONSHIP = /<(?:[\w.-]+:)?Relationship\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>\s*<\/(?:[\w.-]+:)?Relationship\s*>)/g;
const attribute = (element: string, name: string): string => new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(element)?.slice(1).find((v) => v !== undefined) ?? '';
const sourceOf = (rels: string): string => rels.replace(/(^|\/)_rels\//, '$1').replace(/\.rels$/i, '');
const relsOf = (part: string): string => part.replace(/([^/]*)$/, '_rels/$1.rels');

/** Removes the relationships that `drop` names, the parts they lead to, what only those parts lead to, and their content types. */
function dropRelated(files: Parts, touched: Set<string>, drop: (type: string, part: string | null) => boolean): void {
  const gone: string[] = [];
  const write = (name: string, text: string) => {
    files.set(name, Buffer.from(text, 'utf8'));
    touched.add(name);
  };
  for (const [name, data] of files) {
    if (!/\.rels$/i.test(name)) continue;
    const text = data.toString('utf8');
    const next = text.replace(RELATIONSHIP, (element) => {
      const external = attribute(element, 'TargetMode') === 'External';
      const part = external ? null : resolvePartName(attribute(element, 'Target'), sourceOf(name));
      if (!drop(attribute(element, 'Type').split('/').pop()!, part)) return element;
      if (part !== null) gone.push(part);
      return '';
    });
    if (next !== text) write(name, next);
  }
  removeParts(files, touched, gone);
}

/** Removes the relationships of a part that have these ids, and the parts that nothing points to any more. */
export function dropRelationships(files: Parts, touched: Set<string>, source: string, ids: ReadonlySet<string>): void {
  const name = relsOf(source);
  const text = files.get(name)?.toString('utf8');
  if (text === undefined) return;
  const gone: string[] = [];
  const next = text.replace(RELATIONSHIP, (element) => {
    if (!ids.has(attribute(element, 'Id'))) return element;
    const part = attribute(element, 'TargetMode') === 'External' ? null : resolvePartName(attribute(element, 'Target'), source);
    if (part !== null) gone.push(part);
    return '';
  });
  if (next === text) return;
  files.set(name, Buffer.from(next, 'utf8'));
  touched.add(name);
  const pointedTo = (part: string): boolean =>
    [...files].some(([rels, data]) => /\.rels$/i.test(rels) && (data.toString('utf8').match(RELATIONSHIP) ?? []).some((element) => attribute(element, 'TargetMode') !== 'External' && resolvePartName(attribute(element, 'Target'), sourceOf(rels)) === part));
  removeParts(files, touched, gone.filter((part) => !pointedTo(part)));
}

/** Removes parts, what their relationships lead to, and their content types. */
function removeParts(files: Parts, touched: Set<string>, gone: string[]): void {
  const write = (name: string, text: string) => {
    files.set(name, Buffer.from(text, 'utf8'));
    touched.add(name);
  };
  const removed = new Set<string>();
  for (let part = gone.pop(); part !== undefined; part = gone.pop()) {
    const own = files.get(relsOf(part))?.toString('utf8') ?? '';
    for (const element of own.match(RELATIONSHIP) ?? []) {
      const next = attribute(element, 'TargetMode') === 'External' ? null : resolvePartName(attribute(element, 'Target'), part);
      if (next !== null && files.has(next)) gone.push(next);
    }
    for (const name of [part, relsOf(part)]) {
      if (!files.delete(name)) continue;
      touched.add(name);
      removed.add(name.toLowerCase());
    }
  }
  const types = files.get('[Content_Types].xml')?.toString('utf8');
  if (types === undefined) return;
  const next = types.replace(/<(?:[\w.-]+:)?Override\b[^>]*?(?:\/>|>\s*<\/(?:[\w.-]+:)?Override>)/g, (element) => (removed.has(attribute(element, 'PartName').replace(/^\//, '').toLowerCase()) ? '' : element));
  if (next !== types) write('[Content_Types].xml', next);
}

/** Whether a data part is the list of sources of a bibliography, by its first element and not by what a comment in it says. */
const isBibliography = (data: Buffer | undefined): boolean => {
  const xml = data?.toString('utf8').replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g, '').trim() ?? '';
  return /^<(?:[\w.-]+:)?Sources\b[^>]*(?:schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/officeDocument\/(?:2006\/)?bibliography["']/.test(xml);
};

/** A path of a computer, as a picture keeps it when it was inserted from a file. */
const COMPUTER_PATH = /^\s*(?:[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|private|var|tmp|mnt|media|Volumes|root|opt|srv|etc|data)\/|\.\.?[\\/]|~[\\/]|file:)/i;
const PICTURE_ELEMENT = /<(?:wp:docPr|pic:cNvPr|v:imagedata|v:shape)\b(?:[^>"']|"[^"]*"|'[^']*')*>/g;

/** Removes what the package keeps beside its pages. `shown` are the data parts that a content control shows on the page. */
export function removeLeftovers(files: Parts, touched: Set<string>, shown: ReadonlySet<string>): void {
  dropRelated(files, touched, (type, part) => {
    if (type === 'printerSettings' || /^mailMerge|^recipientData$/i.test(type)) return true;
    // Stored data that no control shows (server and add-in properties). The sources of a bibliography are what its fields are made from.
    if (type !== 'customXml' || part === null || shown.has(part)) return false;
    return !isBibliography(files.get(part));
  });
  // Stored data that nothing points to shows nothing either.
  const pointedTo = new Set<string>();
  for (const [name, data] of files) {
    if (!/\.rels$/i.test(name)) continue;
    for (const element of data.toString('utf8').match(RELATIONSHIP) ?? []) pointedTo.add(resolvePartName(attribute(element, 'Target'), sourceOf(name)) ?? '');
  }
  for (const [name, data] of files) {
    if (/^customXml\/item\d*\.xml$/i.test(name) && !pointedTo.has(name) && !shown.has(name) && !isBibliography(data)) {
      // The part goes with its properties, their relationships and the lines that declare them.
      const rels = name.replace(/([^/]+)$/, '_rels/$1.rels');
      // Only its own properties go with it, and not when another part points at them too.
      const usedElsewhere = (part: string) =>
        [...files].some(([other, data]) => other !== rels && /\.rels$/i.test(other) && (data.toString('utf8').match(RELATIONSHIP) ?? []).some((element) => resolvePartName(attribute(element, 'Target'), sourceOf(other)) === part));
      const properties = (files.get(rels)?.toString('utf8').match(RELATIONSHIP) ?? [])
        .map((element) => resolvePartName(attribute(element, 'Target'), name) ?? '')
        .filter((part) => /^customXml\/itemProps\d*\.xml$/i.test(part) && !usedElsewhere(part));
      const companions = [rels, ...properties];
      for (const part of [name, ...companions.filter((part) => files.has(part))]) {
        files.delete(part);
        touched.add(part);
        const types = files.get('[Content_Types].xml')?.toString('utf8');
        const declared = types?.replace(/<Override\b[^>]*?(?:\/>|>\s*<\/Override>)/g, (element) => (attribute(element, 'PartName') === `/${part}` ? '' : element));
        if (declared !== undefined && declared !== types) {
          files.set('[Content_Types].xml', Buffer.from(declared, 'utf8'));
          touched.add('[Content_Types].xml');
        }
      }
    }
  }
  for (const [name, data] of files) {
    if (!/\.(?:xml|rels|vml|svg)$/i.test(name)) continue;
    const text = data.toString('utf8');
    let next = text.replace(/(<!\[CDATA\[[\s\S]*?\]\]>)|<!--[\s\S]*?-->/g, (_all, cdata: string | undefined) => cdata ?? '');
    // A link to a file of the author's computer says who they are and where they keep things; the file's own name is all that stays.
    if (/\.rels$/i.test(name)) {
      next = next.replace(RELATIONSHIP, (element) => {
        const target = attribute(element, 'Target');
        if (attribute(element, 'TargetMode') !== 'External' || !COMPUTER_PATH.test(target) || /\/hyperlink$/.test(attribute(element, 'Type'))) return element;
        const short = target.split(/[\\/]|%5c|%2f/i).pop() || 'linked-file';
        return element.replace(/(\bTarget\s*=\s*)(?:"[^"]*"|'[^']*')/, (_all, key: string) => `${key}"${short}"`);
      });
    }
    if (/^word\//i.test(name)) {
      next = next
        .replace(/<w:mailMerge\b[^>]*?(?:\/>|>[\s\S]*?<\/w:mailMerge>)/g, '')
        .replace(/<w:printerSettings\b[^>]*?(?:\/>|>\s*<\/w:printerSettings>)/g, '')
        .replace(PICTURE_ELEMENT, (element) =>
          element.replace(/\b(name|descr|title|alt|o:title)=(?:"([^"]*)"|'([^']*)')/g, (all, key: string, double?: string, single?: string) =>
            COMPUTER_PATH.test(double ?? single ?? '') ? `${key}="${key === 'name' ? 'Picture' : ''}"` : all
          )
        );
    }
    if (next === text) continue;
    files.set(name, Buffer.from(next, 'utf8'));
    touched.add(name);
  }
}

const PERSON_FIELDS = /^(?:AUTHOR|LASTSAVEDBY|USERNAME|USERINITIALS|USERADDRESS|FILENAME)$/;

/** What the document still holds that can tell who made it or what it was made from, for the caller to look at. */
export function stillHolds(files: Parts): string[] {
  const held = new Set<string>();
  const fields = new Set<string>();
  for (const [name, data] of files) {
    if (/^word\/embeddings\//i.test(name)) held.add('embedded files, such as the workbook behind a chart, with their contents');
    if (/^word\/media\/.*\.(?:tiff?|emf|wmf)$/i.test(name)) held.add('data that TIFF, EMF and WMF pictures carry inside them');
    if (!/^word\/[^/]*\.xml$/i.test(name) || /styles|numbering|settings|fontTable|webSettings/i.test(name)) continue;
    const xml = data.toString('utf8');
    if (/<(?:wp:docPr|pic:cNvPr)\b[^>]*\bdescr=(?:"[^"]+"|'[^']+')/.test(xml)) held.add('descriptions of pictures (alternative text)');
    // A field's instruction can be split over several runs, and written in any case.
    const complex = xml.split(/<w:fldChar\b[^>]*>/).map((piece) => [...piece.matchAll(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g)].map((m) => m[1]).join(''));
    const simple = [...xml.matchAll(/\bw:instr=(?:"([^"]*)"|'([^']*)')/g)].map((m) => m[1] ?? m[2] ?? '');
    for (const instruction of [...complex, ...simple]) {
      const field = /^\s*([A-Za-z]+)/.exec(instruction)?.[1]?.toUpperCase() ?? '';
      if (PERSON_FIELDS.test(field)) fields.add(field);
    }
  }
  if (fields.size > 0) held.add(`what these fields last showed: ${[...fields].sort().join(', ')}`);
  return [...held].sort();
}
