/** Ways around the first security fixes that a review found. */
import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { randomBytes } from 'crypto';
import { run } from '../../packages/cli/src/cli';
import { DocxParser } from '../../packages/engine/src/parser';
import { neutraliseReferences } from '../../packages/engine/src/visual/references';
import { sanitizeDocxBuffer } from '../../packages/engine/src/sanitizer';
import { startHttpServer } from '../../packages/mcp-server/src/http';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { escapeDocumentTags } from '../../packages/engine/src/export/safe-output';
import { cleanSvgPart, textChunkReachesOut } from '../../packages/engine/src/visual/embedded-references';
import { withSpilledResult } from '../../packages/cli/src/cli/session-cmd';

const TOKEN_2 = 'a-token-for-these-tests-0123456789';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SECRET = 'file:///home/someone/outside/secret.png';
const rel = (id: string, type: string, target: string, mode = '') => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`;
const docx = (change: { rel?: string; body?: string; types?: string; parts?: Record<string, Buffer | string> }): Buffer => {
  const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
  const edit = (name: string, find: string, text: string) => zip.updateFile(name, Buffer.from(zip.readAsText(name).replace(find, text)));
  if (change.body) edit('word/document.xml', '<w:body>', `<w:body>${change.body}`);
  if (change.rel) edit('word/_rels/document.xml.rels', '</Relationships>', `${change.rel}</Relationships>`);
  if (change.types) edit('[Content_Types].xml', '</Types>', `${change.types}</Types>`);
  for (const [name, data] of Object.entries(change.parts ?? {})) zip.addFile(name, Buffer.from(data));
  return zip.toBuffer();
};
const bibliography = (ns: string) => `<b:Sources xmlns:b="${ns}"><b:Source>SOURCE-book</b:Source></b:Sources>`;
const readable = (buf: Buffer): string =>
  new AdmZip(buf)
    .getEntries()
    .map((e) => e.getData())
    .map((d) => `${d.toString('utf8')}${d.toString('utf16le')}${Buffer.from(d.subarray(0, d.length - (d.length % 2))).swap16().toString('utf16le')}`)
    .join('\n')
    .replace(/data:image\/svg\+xml;base64,([A-Za-z0-9+/=]+)/g, (_m, b: string) => Buffer.from(b, 'base64').toString('utf8'));
const image = `<image xlink:href="${SECRET}"/>`;
const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">${image}</svg>`;
const picture = (data: Buffer | string, types = '') => docx({ rel: rel('rX', 'image', 'media/x.svg'), types, parts: { 'word/media/x.svg': data } });
const field = (instruction: string) => `<w:p><w:fldSimple w:instr="${instruction.replace(/"/g, '&quot;')}"><w:r><w:t>cached</w:t></w:r></w:fldSimple></w:p>`;

describe('a file of this computer, named another way', () => {
  it.each<[string, Buffer, boolean]>([
    ['UTF-16 without a mark, little endian', picture(Buffer.from(svg, 'utf16le')), false],
    ['UTF-16 without a mark, big endian', picture(Buffer.from(svg, 'utf16le').swap16()), false],
    ['an SVG declared as an OOXML part', picture(svg, '<Override PartName="/word/media/x.svg" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>'), false],
    ['beside a web address in one field, network allowed', docx({ body: field(`INCLUDETEXT "${SECRET}" "https://example.com/a"`) }), true],
    ['a name with no extension in a field', docx({ body: field('INCLUDEPICTURE "secret_png"') }), false],
    ['an SVG written into a chunk as an address', docx({ rel: rel('rX', 'aFChunk', 'c.html'), parts: { 'word/c.html': `<img src="data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}">` } }), false],
    ['a web page chunk with a base address', docx({ rel: rel('rX', 'aFChunk', 'c.html'), parts: { 'word/c.html': '<base href="/home/someone/outside/"><img srcset="secret.png 1x">' } }), false],
    ['an internal relationship that leaves the package', docx({ rel: rel('rX', 'image', '../../../home/someone/outside/secret.png') }), false],
    ['a file address with an escaped colon', docx({ rel: rel('rX', 'image', 'file%3a///home/someone/outside/secret.png') }), false],
  ])('%s', (_name, input, network) => {
    const out = neutraliseReferences(input, { keepNetwork: network });
    expect(readable(out.docx)).not.toMatch(/secret[._]png|someone\/outside/);
  });

  it('leaves an icon with a plain document type as it is, and data that only holds an SVG', () => {
    const icon = '<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd"><svg xmlns="http://www.w3.org/2000/svg"><rect/></svg>';
    const input = docx({ rel: rel('rX', 'image', 'media/x.svg'), parts: { 'word/media/x.svg': icon, 'customXml/item1.xml': `<store>${svg}</store>` } });
    expect(neutraliseReferences(input).docx).toBe(input);
  });
});

describe('sanitize', () => {
  it('is not talked into keeping stored data by a comment, and removes data with no relationship', () => {
    const input = docx({ rel: rel('rX', 'customXml', '../customXml/item1.xml'), parts: { 'customXml/item1.xml': '<r><!-- officeDocument/2006/bibliography -->MARK-one</r>', 'customXml/item2.xml': '<r>MARK-two</r>' } });
    expect(readable(sanitizeDocxBuffer(input).buffer)).not.toContain('MARK-');
  });
  it('keeps the sources of a strict bibliography', () => {
    const input = docx({ rel: rel('rX', 'customXml', '../customXml/item1.xml'), parts: { 'customXml/item1.xml': bibliography('http://purl.oclc.org/ooxml/officeDocument/bibliography') } });
    expect(readable(sanitizeDocxBuffer(input).buffer)).toContain('SOURCE-book');
  });
  it('removes paths however they are written, and names every person field that is left', () => {
    const drawing = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1" cy="1"/><wp:docPr id="1" name=' /opt/ann/a.png' descr='../ann/b.png'/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="urn:x"/></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const split = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> au</w:instrText></w:r><w:r><w:instrText>thor </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>x</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const out = sanitizeDocxBuffer(docx({ body: drawing + split + field(' USERNAME ').replace(/"/g, "'"), parts: { 'word/media/x.svg': '<svg xmlns="http://www.w3.org/2000/svg"><!-- MARK-svg --></svg>' } }));
    expect(readable(out.buffer)).not.toMatch(/\/ann\/|MARK-svg/);
    expect(out.report.stillHolds.join(' ')).toMatch(/AUTHOR, USERNAME/);
  });
});

describe('exports', () => {
  it('write no tag from a header, a picture name or a chart, and no script link behind unusual spaces', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-bypass-'));
    const zip = new AdmZip(docx({ rel: rel('rL', 'hyperlink', '&#160;javascript:alert(1)', ' TargetMode="External"'), body: `<w:p><w:hyperlink xmlns:r="${R}" r:id="rL"><w:r><w:t>bad</w:t></w:r></w:hyperlink></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii="A&lt;script&gt;"/></w:rPr><w:t>x</w:t></w:r></w:p>` }));
    zip.addFile('word/header1.xml', Buffer.from('<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>&lt;img src=x onerror=a()&gt;</w:t></w:r></w:p></w:hdr>'));
    zip.updateFile('word/_rels/document.xml.rels', Buffer.from(zip.readAsText('word/_rels/document.xml.rels').replace('</Relationships>', `${rel('rH', 'header', 'header1.xml')}</Relationships>`)));
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace(/<w:sectPr\b[^>]*>/, `$&<w:headerReference xmlns:r="${R}" w:type="default" r:id="rH"/>`)));
    zip.writeZip(path.join(dir, 'a.docx'));
    for (const format of ['html', 'markdown']) {
      expect(await run(['export', path.join(dir, 'a.docx'), '--format', format, '-o', path.join(dir, `a.${format}`)])).toBe(0);
      expect(fs.readFileSync(path.join(dir, `a.${format}`), 'utf8')).not.toMatch(/<script|<img src=x|\sjavascript:/i);
    }
    fs.rmSync(dir, { recursive: true, force: true });
  });
});

describe('the HTTP server', () => {
  const TOKEN = 'test-token-0123456789abcdef-0123456789';
  const sized = (megabytes: number, part = 'word/document.xml'): Buffer => {
    const body = `<w:p><w:r><w:t>${'word '.repeat(20)}</w:t></w:r></w:p>`.repeat(Math.ceil((megabytes * 1024 * 1024) / 130));
    const zip = new AdmZip(docx({}));
    if (part === 'word/document.xml') zip.updateFile(part, Buffer.from(zip.readAsText(part).replace('<w:body>', `<w:body>${body}`)));
    else if (part.endsWith('.xlsx')) {
      const inner = new AdmZip();
      inner.addFile('xl/sheet.xml', Buffer.from(body));
      zip.addFile(part, inner.toBuffer());
    } else zip.addFile(part, Buffer.from(body));
    return zip.toBuffer();
  };

  it('counts uploads that arrive together, and XML under any name', async () => {
    const own = await startHttpServer({ token: TOKEN, port: 0, maxXmlBytes: 1024 * 1024, maxTotalXmlBytes: 1536 * 1024 });
    const send = (body: Buffer) => fetch(`http://127.0.0.1:${own.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}` }, body: new Uint8Array(body) });
    try {
      expect((await send(sized(2, 'word/custom.bin'))).status).toBe(413);
      expect((await send(sized(2, 'word/embeddings/book.xlsx'))).status).toBe(413);
      const statuses = (await Promise.all([1, 2, 3, 4].map(() => send(sized(0.8))))).map((r) => r.status);
      expect(statuses.filter((s) => s === 200)).toHaveLength(1);
    } finally {
      await own.close();
    }
  }, 60_000);
});

describe('an SVG picture that names nothing to be read', () => {
  const ns = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"';
  const font = `data:font/woff2;base64,${Buffer.from('wOF2 font bytes').toString('base64')}`;
  it.each([
    ['a web link around a shape', `<svg ${ns}><a xlink:href="https://example.com/why"><rect/></a></svg>`],
    ['an embedded font', `<svg ${ns}><style>@font-face { font-family: x; src: url(${font}) format("woff2"); }</style><text>a</text></svg>`],
    ['a warning link beside a fallback, as drawing tools write it', `<svg ${ns}><switch><g requiredFeatures="x"/><a transform="translate(0,-5)" xlink:href="https://example.com/faq" target="_blank"><text>Text is not SVG</text></a></switch></svg>`],
    ['a picture written into it', `<svg ${ns}><image xlink:href="data:image/png;base64,iVBORw0KGgo="/></svg>`],
  ])('is drawn as it is: %s', (_name, svg) => {
    const input = docx({ rel: rel('rX', 'image', 'media/x.svg'), parts: { 'word/media/x.svg': svg } });
    expect(neutraliseReferences(input).docx).toBe(input);
  });

  it('is still replaced when an address written into it holds another picture that reaches out', () => {
    const inner = Buffer.from(`<svg ${ns}>${image}</svg>`).toString('base64');
    for (const address of [`data:font/woff2;base64,${inner}`, `data:text/plain,${encodeURIComponent(`<svg>${image}</svg>`)}`]) {
      const out = neutraliseReferences(docx({ rel: rel('rX', 'image', 'media/x.svg'), parts: { 'word/media/x.svg': `<svg ${ns}><image xlink:href="${address}"/></svg>` } }));
      expect(out.local.length, address.slice(0, 30)).toBeGreaterThan(0);
    }
  });
});

describe('what a sanitized copy says about the computer it came from', () => {
  it('keeps only the file name of a linked picture or document', () => {
    const input = docx({
      rel: rel('rX', 'image', 'file:///C:\\Users\\ann\\Pictures\\chart.png', ' TargetMode="External"') + rel('rY', 'subDocument', 'file:///home/ann/books/q3.xlsx', ' TargetMode="External"'),
    });
    const rels = new AdmZip(sanitizeDocxBuffer(input).buffer).readAsText('word/_rels/document.xml.rels');
    expect(rels).not.toMatch(/ann|Users|home/);
    expect(rels).toContain('Target="chart.png"');
    expect(rels).toContain('Target="q3.xlsx"');
  });
});

describe('ways found by the second review', () => {
  it.each([
    ['backticks in two paragraphs', '*Header: note `here*\n\n<img src=x onerror=alert(1)>\n\n*Footer: end`*'],
    ['backticks in two cells', '| `a | <img src=x onerror=alert(1)> | b` |'],
    ['the end of a link without a link', 'x ](<img src=x onerror=alert(1)>)'],
  ])('writes no tag through %s', (_what, markdown) => {
    expect(escapeDocumentTags(markdown)).not.toContain('<img');
  });

  it('keeps code and links as they are', () => {
    const own = 'a `<div>` b\n\n| `x<br/>y` |\n\n[a](<https://e.example/(x)>) [b](<./my file.docx>) [c](<#a b>)';
    expect(escapeDocumentTags(own)).toBe(own);
  });

  const drawn = (doctype: string) => cleanSvgPart(Buffer.from(`${doctype}<svg xmlns="http://www.w3.org/2000/svg"/>`));

  it('takes only the public document type of SVG for harmless', () => {
    expect(drawn('<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">')).toBeNull();
    expect(drawn('<!DOCTYPE svg SYSTEM "file:///etc/passwd">')).not.toBeNull();
    expect(drawn('<!DOCTYPE svg PUBLIC "x" "http://e.example/a.dtd">')).not.toBeNull();
    expect(cleanSvgPart(Buffer.from(`\uFEFF${svg}`.split('').join('\0') + '\0', 'utf16le'))).not.toBeNull();
  });

  it('reads a data address whose base64 mark is not last', () => {
    const body = Buffer.from(svg).toString('base64');
    expect(drawn('')).toBeNull();
    expect(textChunkReachesOut(Buffer.from(`<img src="data:image/png;base64;charset=utf-8,${body}">`))).toBe(true);
  });

  it('leaves text that only speaks of files and links', () => {
    expect(textChunkReachesOut(Buffer.from('<p>see file: readme, enter url(s), then @import it</p>'))).toBe(false);
    expect(textChunkReachesOut(Buffer.from('{\\rtf1 please include this, see link below, file: x}'))).toBe(false);
    for (const reaching of ['<p style="background:url(file:///a)">', '<style>@import "a.css";</style>', '<img src="file:///a.png">', '<object data=file:///a>']) {
      expect(textChunkReachesOut(Buffer.from(reaching)), reaching).toBe(true);
    }
  });

  it('counts XML nested deep, and not fonts or PDF files', async () => {
    const wrap = (name: string, data: Buffer) => {
      const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
      zip.addFile(name, data);
      return zip.toBuffer();
    };
    const big = Buffer.from(`<a>${'x'.repeat(2 * 1024 * 1024)}</a>`);
    const nested = wrap('word/embeddings/c.docx', wrap('word/embeddings/b.xlsx', wrap('word/embeddings/a.zip', wrap('word/big.xml', big))));
    const font = wrap('word/fonts/a.ttf', Buffer.concat([Buffer.from([0, 1, 0, 0]), randomBytes(2 * 1024 * 1024)]));
    const pdf = wrap('word/embeddings/a.pdf', Buffer.concat([Buffer.from('%PDF-1.7\n'), randomBytes(2 * 1024 * 1024)]));
    const own = await startHttpServer({ token: TOKEN_2, port: 0, maxXmlBytes: 1024 * 1024 });
    const send = async (body: Buffer) => (await fetch(`http://127.0.0.1:${own.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN_2}` }, body: new Uint8Array(body) })).status;
    try {
      expect(await send(nested)).toBe(413);
      expect(await send(font)).toBe(200);
      expect(await send(pdf)).toBe(200);
    } finally {
      await own.close();
    }
  }, 60_000);

  it('reads a large result only from the folder the background program writes to', () => {
    const elsewhere = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-elsewhere-'));
    const own = path.join(elsewhere, 'astra-worker-x');
    fs.mkdirSync(own, { mode: 0o700 });
    const file = path.join(own, 'r.json');
    fs.writeFileSync(file, '{"a":1}');
    const refused = withSpilledResult({ ok: true, resultPath: file }, os.tmpdir());
    expect(refused.ok).toBe(false);
    expect(fs.existsSync(file)).toBe(true);
    expect(withSpilledResult({ ok: true, resultPath: file }, elsewhere)).toMatchObject({ ok: true, result: { a: 1 } });
    fs.rmSync(elsewhere, { recursive: true, force: true });
  });

  it('leaves no trace of stored data that nothing points to', () => {
    const override = (name: string) => `<Override PartName="/customXml/${name}" ContentType="application/xml"/>`;
    const clean = sanitizeDocxBuffer(
      docx({
        types: override('item7.xml') + override('itemProps7.xml'),
        parts: { 'customXml/item7.xml': '<a/>', 'customXml/itemProps7.xml': '<b/>', 'customXml/_rels/item7.xml.rels': `<Relationships>${rel('r1', 'customXmlProps', 'itemProps7.xml')}</Relationships>` },
      }),
      {}
    );
    const zip = new AdmZip(clean.buffer);
    expect(zip.getEntries().map((e) => e.entryName).filter((n) => n.startsWith('customXml/'))).toEqual([]);
    expect(zip.readAsText('[Content_Types].xml')).not.toContain('item');
  });
});

describe('ways found by the third review', () => {
  it('removes only the properties of stored data, and only those nothing else uses', () => {
    const clean = sanitizeDocxBuffer(
      docx({
        rel: rel('rX', 'customXml', '../customXml/item1.xml'),
        parts: {
          'customXml/item1.xml': bibliography('http://schemas.openxmlformats.org/officeDocument/2006/bibliography'),
          'customXml/itemProps1.xml': '<b/>',
          'customXml/_rels/item1.xml.rels': `<Relationships>${rel('r1', 'customXmlProps', 'itemProps1.xml')}</Relationships>`,
          'customXml/item2.xml': '<a/>',
          'customXml/_rels/item2.xml.rels': `<Relationships>${rel('r1', 'customXmlProps', 'itemProps1.xml')}${rel('r2', 'x', '../word/document.xml')}${rel('r3', 'x', 'item1.xml')}</Relationships>`,
        },
      }),
      {}
    );
    const names = new AdmZip(clean.buffer).getEntries().map((e) => e.entryName);
    expect(names).toEqual(expect.arrayContaining(['word/document.xml', 'customXml/item1.xml', 'customXml/itemProps1.xml']));
    expect(names).not.toContain('customXml/item2.xml');
  });

  it.each([
    '<p title="a>b" style="background:url(file:///etc/passwd)">hi</p>',
    '<img title="a>b" srcset="http://e.example/x.png 1x">',
    '<?xml-stylesheet href="http://e.example/x.xsl"?><html/>',
    '{\\rtf1 {\\* \\template file:///etc/passwd}}',
    '{\\rtf1 {\\*\n\\template file:///etc/passwd}}',
    '{\\rtf1 {\\*\\FLDINST INCLUDEPICTURE "file:///etc/passwd"}}',
    '{\\rtf1 {\\PibName file:///etc/passwd}}',
  ])('leaves out embedded text that reads a file: %s', (text) => {
    expect(textChunkReachesOut(Buffer.from(text))).toBe(true);
  });

  it('keeps rich text that only holds a written backslash', () => {
    expect(textChunkReachesOut(Buffer.from('{\\rtf1 the folder C:\\\\template and file: x}'))).toBe(false);
  });

  it('reads an SVG written in UTF-32 with its mark, big end first', () => {
    const wide = Buffer.concat([Buffer.from([0, 0, 0xfe, 0xff]), ...[...svg].map((c) => Buffer.from([0, 0, 0, c.charCodeAt(0)]))]);
    expect(cleanSvgPart(wide)).not.toBeNull();
  });

  it.each(['> | `a | <img src=x onerror=alert(1)> | b` |', '| `a\\\\| <img src=x onerror=alert(1)>` |'])('writes no tag through %s', (markdown) => {
    expect(escapeDocumentTags(markdown)).not.toContain('<img');
  });

  it('keeps code that follows a written backslash', async () => {
    const own = 'a \\\\`<div>` b';
    expect(escapeDocumentTags(own)).toBe(own);
    const result = await composeDocument(DocxParser.createNewDocument('blank'), `${own}\n`);
    expect(result.success, JSON.stringify(result)).toBe(true);
  });
});
