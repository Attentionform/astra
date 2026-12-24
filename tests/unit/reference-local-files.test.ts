/** A render never reads a file of this computer that the document names, however it names it. */
import { describe, expect, it } from 'vitest';
import * as zlib from 'zlib';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { neutraliseReferences } from '../../packages/engine/src/visual/references';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SECRET = 'file:///home/someone/outside/secret.png';
const rel = (type: string, target: string, external = false) => `<Relationship Id="rX" Type="${R}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
const docx = (change: { rel?: string; body?: string; parts?: Record<string, Buffer | string> }): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const edit = (name: string, find: string, text: string) => zip.updateFile(name, Buffer.from(zip.readAsText(name).replace(find, text)));
  if (change.body) edit('word/document.xml', '<w:body>', `<w:body>${change.body}`);
  if (change.rel) edit('word/_rels/document.xml.rels', '</Relationships>', `${change.rel}</Relationships>`);
  for (const [name, data] of Object.entries(change.parts ?? {})) zip.addFile(name, Buffer.from(data));
  return zip.toBuffer();
};
/** Every byte a renderer can read, packages and compressed pictures inside the package opened. */
const readable = (buf: Buffer): string =>
  new AdmZip(buf)
    .getEntries()
    .map((entry) => {
      const data = entry.getData();
      if (data[0] === 0x50 && data[1] === 0x4b) return readable(data);
      if (data[0] === 0x1f && data[1] === 0x8b) return zlib.gunzipSync(data).toString('utf8');
      return data.toString('utf8').replace(/data:image\/(?:svg\+xml|png);base64,([A-Za-z0-9+/=]+)/g, (_m, b: string) => Buffer.from(b, 'base64').toString('utf8'));
    })
    .join('\n');
const svg = (inner: string, before = '') => `${before}<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">${inner}</svg>`;
const image = `<image width="9" height="9" xlink:href="${SECRET}"/>`;
const picture = (name: string, data: Buffer | string) => docx({ rel: rel('image', `media/${name}`), parts: { [`word/media/${name}`]: data } });
const field = (instruction: string) => `<w:p><w:fldSimple w:instr="${instruction.replace(/"/g, '&quot;')}"><w:r><w:t>cached</w:t></w:r></w:fldSimple></w:p>`;

describe('a file of this computer named by a document', () => {
  const chunk = docx({ rel: rel('image', SECRET, true) });
  it.each([
    ['a linked picture', docx({ rel: rel('image', SECRET, true) })],
    ['a linked picture by its path', docx({ rel: rel('image', '/home/someone/outside/secret.png', true) })],
    ['an attached template', docx({ rel: rel('attachedTemplate', 'file:///home/someone/outside/secret.png', true) })],
    ['a relationship with no mode that names a file address', docx({ rel: rel('image', SECRET) })],
    ['a picture inside an SVG picture', picture('x.svg', svg(image))],
    ['an SVG picture named .png', picture('x.png', svg(image))],
    ['a compressed SVG picture', picture('x.png', zlib.gzipSync(svg(image)))],
    ['an SVG picture inside an SVG picture', picture('x.svg', svg(`<image xlink:href="data:image/svg+xml;base64,${Buffer.from(svg(image)).toString('base64')}"/>`))],
    ['an SVG picture that claims to be a PNG inside an SVG picture', picture('x.svg', svg(`<image xlink:href="data:image/png;base64,${Buffer.from(svg(image)).toString('base64')}"/>`))],
    ['an SVG entity', picture('x.svg', svg('<image xlink:href="&u;"/>', `<!DOCTYPE svg [<!ENTITY u "${SECRET}">]>`))],
    ['an SVG style', picture('x.svg', svg(`<style>rect { fill: url(${SECRET}) }</style><rect/>`))],
    ['an SVG stylesheet instruction', picture('x.svg', svg('<rect/>', `<?xml-stylesheet href="${SECRET}"?>`))],
    ['a document inside the document', docx({ rel: rel('aFChunk', 'chunk.docx'), parts: { 'word/chunk.docx': chunk } })],
    ['a web page inside the document', docx({ rel: rel('aFChunk', 'chunk.html'), parts: { 'word/chunk.html': `<html><body><img src="${SECRET}"></body></html>` } })],
    ['a field that includes a picture', docx({ body: field(`INCLUDEPICTURE "${SECRET}"`) })],
  ])('is not there to be read: %s', (_name, input) => {
    const out = neutraliseReferences(input);
    expect(readable(out.docx)).not.toContain('secret.png');
    expect(out.local.length).toBeGreaterThan(0);
  });

  it('leaves a document with its own pictures and web links as it is', () => {
    const own = svg('<defs><linearGradient id="g"/></defs><rect fill="url(#g)"/><use xlink:href="#g"/><image xlink:href="data:image/png;base64,iVBORw0KGgo="/>');
    const input = docx({ rel: rel('image', 'media/x.svg') + rel('hyperlink', 'file:///home/someone/notes.txt', true).replace('rX', 'rY'), parts: { 'word/media/x.svg': own } });
    const out = neutraliseReferences(input);
    expect(out.docx).toBe(input);
    expect(out.local).toEqual([]);
  });
});
