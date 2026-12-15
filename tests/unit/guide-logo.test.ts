/**
 * The Brand section of a style guide (UI-2): `Logo` is an image file in the folder of the guide. It replaces the sample logo in the logo place of
 * a new template, and with `Logo In Header: true` it also sits at the left of the header of the pages.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import AdmZip from 'adm-zip';
import * as crypto from 'crypto';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import * as zlib from 'zlib';
import '../../packages/engine/src/operation-engine'; // a template recipe runs on the engine
import { DocxParser } from '../../packages/engine/src/parser';
import { composeDocument } from '../../packages/engine/src/compose/markdown';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';
import { resolveStyleGuide } from '../../packages/engine/src/style-guide/resolve';
import { templateRecipe } from '../../packages/engine/src/templates';
import { SAMPLE_LOGO } from '../../packages/engine/src/operations/sample-logo';

/** A PNG of one colour, made here so the test holds no binary file. */
function png(width: number, height: number, rgb: [number, number, number]): Buffer {
  const crc = (buf: Buffer): number => {
    let c = ~0;
    for (const byte of buf) {
      c ^= byte;
      for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
    return ~c >>> 0;
  };
  const chunk = (type: string, data: Buffer): Buffer => {
    const body = Buffer.concat([Buffer.from(type), data]);
    const out = Buffer.alloc(12 + data.length);
    out.writeUInt32BE(data.length, 0);
    body.copy(out, 4);
    out.writeUInt32BE(crc(body), 8 + data.length);
    return out;
  };
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  header.set([8, 2, 0, 0, 0], 8);
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({ length: width }, () => rgb).flat())]);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', header), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array.from({ length: height }, () => row)))), chunk('IEND', Buffer.alloc(0))]);
}

const sha = (buf: Buffer): string => crypto.createHash('sha256').update(buf).digest('hex');
const LOGO = png(120, 48, [200, 40, 40]);
let dir: string;

beforeAll(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-logo-'));
  fs.writeFileSync(path.join(dir, 'acme.png'), LOGO);
  fs.writeFileSync(path.join(dir, 'notes.png'), 'this is not a picture');
  fs.writeFileSync(path.join(dir, 'in-header.md'), '# Style Guide: Acme\n\n## Palette\n\n- Primary: #7A1F1F\n\n## Brand\n\n- Logo: acme.png\n- Logo In Header: true\n');
  fs.writeFileSync(path.join(dir, 'cover-only.md'), '# Style Guide: Acme\n\n## Brand\n\n- Logo: acme.png\n');
  fs.writeFileSync(path.join(dir, 'outside.md'), '# Style Guide: Acme\n\n## Brand\n\n- Logo: ../acme.png\n');
  fs.writeFileSync(path.join(dir, 'broken.md'), '# Style Guide: Acme\n\n## Brand\n\n- Logo: notes.png\n');
  fs.writeFileSync(path.join(dir, 'missing.md'), '# Style Guide: Acme\n\n## Brand\n\n- Logo: nothing-here.png\n');
});
afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));

const guide = (name: string) => resolveStyleGuide(path.join(dir, name), { allowedDir: dir });
const make = (template: string, name: string): DocxParser => DocxParser.createNewDocument(template, { guide: guide(name).config });
const media = (parser: DocxParser): string[] => {
  const zip = new AdmZip(parser.rezip());
  return zip.getEntries().filter((e) => e.entryName.startsWith('word/media/')).map((e) => sha(e.getData()));
};
const headerDrawings = (parser: DocxParser): number[] => {
  const zip = new AdmZip(parser.rezip());
  return zip.getEntries().filter((e) => /^word\/header\d+\.xml$/.test(e.entryName)).map((e) => (zip.readAsText(e.entryName).match(/<w:drawing>/g) ?? []).length);
};

describe('the Brand section', () => {
  it('reads Logo and Logo In Header', () => {
    const { config, warnings } = parseStyleGuide('# Style Guide: T\n\n## Brand\n\n- Logo: logo.png\n- Logo In Header: yes\n');
    expect(warnings).toEqual([]);
    expect(config.brand).toMatchObject({ logo: 'logo.png', logoInHeader: true });
    expect(config.explicit).toContain('brand.logo');
  });

  it.each(['../logo.png', '/etc/logo.png', 'C:\\logo.png', 'logo.pdf', 'folder/..\\logo.png'])('refuses %s as a logo file and says so', (value) => {
    const { config, warnings } = parseStyleGuide(`# Style Guide: T\n\n## Brand\n\n- Logo: ${value}\n`);
    expect(config.brand?.logo).toBeUndefined();
    expect(warnings.join(' ')).toMatch(/Logo .* is not the name of an image file/);
  });

  it('suggests the key for a misspelling', () => {
    expect(parseStyleGuide('# Style Guide: T\n\n## Brand\n\n- Logoo: a.png\n').warnings.join(' ')).toMatch(/did you mean 'Logo'/);
  });

  it('reads the file from the folder of the guide when the guide is a file', () => {
    const resolved = guide('cover-only.md');
    expect(resolved.warnings).toEqual([]);
    expect(Buffer.from(resolved.config.brand!.logoData!, 'base64')).toEqual(LOGO);
  });

  it.each([
    ['outside.md', /is not the name of an image file/],
    ['broken.md', /Logo is not used: .*(Invalid image|magic)/i],
    ['missing.md', /Logo is not used/],
  ])('%s: the guide still works, without a logo, and a note says why', (name, note) => {
    const { config, warnings } = guide(name);
    expect(config.brand?.logoData).toBeUndefined();
    expect(config.explicit ?? []).not.toContain('brand.logo');
    expect(warnings.join(' ')).toMatch(note);
  });
});

describe('a template made with a logo in the guide', () => {
  it.each(['report', 'proposal', 'letter', 'memo', 'invoice'])('%s: the logo place holds the logo and no sample is left', (name) => {
    const parser = make(name, 'cover-only.md');
    expect(media(parser)).toEqual([sha(LOGO)]);
    expect(media(parser)).not.toContain(sha(Buffer.from(SAMPLE_LOGO.replace(/^data:image\/[\w.+-]+;base64,/, ''), 'base64')));
    // The place stays named, so the logo can be replaced again.
    expect(new AdmZip(parser.rezip()).readAsText('word/document.xml')).toContain('astra_slot_logo');
    expect(headerDrawings(parser).every((n) => n === 0)).toBe(true);
  });

  it('a template without a logo place takes the logo only in the header, and only if the guide asks', () => {
    expect(media(make('newsletter', 'cover-only.md'))).toEqual([]);
    expect(media(make('newsletter', 'in-header.md'))).toEqual([sha(LOGO)]);
  });

  it('Logo In Header puts a floating picture in the header of the pages, not on a bleeding cover', () => {
    const report = make('report', 'in-header.md');
    // Two sections: the cover has a spacer header, and the logo is in the header of the section after it.
    expect(headerDrawings(report).filter((n) => n > 0)).toEqual([1]);
    const zip = new AdmZip(report.rezip());
    const header = zip.getEntries().filter((e) => /^word\/header\d+\.xml$/.test(e.entryName)).map((e) => zip.readAsText(e.entryName)).find((x) => x.includes('<w:drawing>'))!;
    expect(header).toContain('<wp:anchor');
    expect(header).toContain('astra_slot_logo');
    // Letter and memo have one section: the logo is in the header of the only section.
    expect(headerDrawings(make('letter', 'in-header.md')).filter((n) => n > 0)).toEqual([1]);
  });

  it('one fill with the name logo replaces the logo in the cover and in the header', async () => {
    const parser = make('letter', 'in-header.md');
    const other = png(60, 60, [10, 10, 200]);
    const ast = await parser.getAST();
    const { OperationEngine } = await import('../../packages/engine/src/operation-engine');
    const result = await new OperationEngine(ast, parser).executeBatch({ operations: [{ action: 'fill', values: { logo: { fileData: other.toString('base64') } }, all: true }] as never });
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    // What the document points at, not what the package still holds: the old picture may stay in the package until it is saved.
    const zip = new AdmZip(parser.rezip());
    const used = zip.getEntries().filter((e) => /^word\/(document|header\d+)\.xml$/.test(e.entryName)).flatMap((e) => {
      const rels = zip.readAsText(e.entryName.replace('word/', 'word/_rels/') + '.rels');
      return [...zip.readAsText(e.entryName).matchAll(/r:embed="([^"]+)"/g)].map((m) => {
        const target = new RegExp(`<Relationship [^>]*Id="${m[1]}"[^>]*Target="([^"]+)"|<Relationship [^>]*Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(rels)!;
        return sha(zip.readFile(`word/${target[1] ?? target[2]}`)!);
      });
    });
    expect(used.length).toBe(2);
    expect(used.every((v) => v === sha(other))).toBe(true);
  });

  it('the printed recipe is the same with and without a logo: it holds no picture data', () => {
    const plain = JSON.stringify(templateRecipe('report', { width: 12240, height: 15840, top: 1440, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720 } as never));
    const branded = JSON.stringify(templateRecipe('report', { width: 12240, height: 15840, top: 1440, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720 } as never, { logo: LOGO.toString('base64') }));
    expect(branded).toEqual(plain);
    expect(plain).not.toContain(LOGO.toString('base64'));
  });

  it('a guide without a Brand section changes nothing, and the sample logo stays', () => {
    const parser = DocxParser.createNewDocument('report', { guide: parseStyleGuide('# Style Guide: T\n\n## Palette\n\n- Primary: #7A1F1F\n').config });
    expect(media(parser)).toHaveLength(1);
    expect(media(parser)).not.toContain(sha(LOGO));
  });

  it('composing Markdown into the branded template still replaces the sample body', async () => {
    const parser = make('report', 'in-header.md');
    const result = await composeDocument(parser, '# Q3 Review\n\n*Results*\n\n## Summary\n\nText.\n');
    expect(result.success, JSON.stringify(result.errors)).toBe(true);
    expect(result.warnings.filter((w) => /TEMPLATE_|edited the sample/.test(w))).toEqual([]);
    expect(new AdmZip(parser.rezip()).readAsText('word/document.xml')).not.toContain('[Executive summary');
  });
});
