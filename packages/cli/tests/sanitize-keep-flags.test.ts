import { describe, it, expect, vi, beforeAll, beforeEach, afterAll, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { run } from '../src/cli';
import { AdmZip, createBlankDocxBuffer, validateDocxBuffer } from '@attentionform/astra-engine';
import { useReproducibleOutput } from '../../../tests/helpers/reproducible';

useReproducibleOutput();

/**
 * `--revisions keep` and `--comments keep` leave that content in the file, and everything unseen is still removed from it.
 * This file runs the real command on a Word-made file and on a generated one.
 */
const ROOT = path.resolve(__dirname, '..', '..', '..');
// Word-made: a deleted paragraph that carries a comment thread; properties, authors and edit-session tags in it.
const WORD_FIXTURE = path.join(ROOT, 'tests', 'fixtures', 'word-revisions', 'delete-paragraph-comment-thread.docx');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ACCOUNT_ID = 'S-1-5-21-123456789-alice@corp.example';
const DELETED_EMAIL = 'bob@example.com';
const COMMENT_EMAIL = 'carol@example.org';
const A = 'w:author="Carol Author" w:date="2026-01-01T00:00:00Z"';

/**
 * Generated: a comment on text that stays, an inserted run, a deleted run that holds an email address, a comment that
 * holds another one, and a people part with an account id.
 */
function generated(): Buffer {
  const z = new AdmZip(createBlankDocxBuffer('blank'));
  const body =
    '<w:body>' +
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>commented text</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>' +
    `<w:p><w:ins w:id="10" ${A}><w:r><w:t>inserted words</w:t></w:r></w:ins><w:del w:id="11" ${A}><w:r><w:delText>mail ${DELETED_EMAIL} now</w:delText></w:r></w:del></w:p>`;
  z.updateFile('word/document.xml', Buffer.from(z.readAsText('word/document.xml').replace(/<w:body>[\s\S]*?(<w:sectPr>)/, `${body}$1`)));
  z.addFile(
    'word/comments.xml',
    Buffer.from(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="Alice Reviewer" w:date="2026-01-01T00:00:00Z" w:initials="AR"><w:p><w:r><w:t>write to ${COMMENT_EMAIL}</w:t></w:r></w:p></w:comment></w:comments>`
    )
  );
  z.addFile(
    'word/people.xml',
    Buffer.from(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Alice Reviewer"><w15:presenceInfo w15:providerId="AD" w15:userId="${ACCOUNT_ID}"/></w15:person></w15:people>`
    )
  );
  z.updateFile(
    '[Content_Types].xml',
    Buffer.from(
      z
        .readAsText('[Content_Types].xml')
        .replace(
          '</Types>',
          '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/></Types>'
        )
    )
  );
  z.updateFile(
    'word/_rels/document.xml.rels',
    Buffer.from(
      z
        .readAsText('word/_rels/document.xml.rels')
        .replace(
          '</Relationships>',
          '<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/><Relationship Id="rIdP1" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/></Relationships>'
        )
    )
  );
  return z.toBuffer();
}

let dir: string;
let genFile: string;
let stdout: string[];
let stderr: string[];
beforeAll(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'san-keep-'));
  genFile = path.join(dir, 'generated.docx');
  fs.writeFileSync(genFile, generated());
});
afterAll(() => fs.rmSync(dir, { recursive: true, force: true }));
beforeEach(() => {
  stdout = [];
  stderr = [];
  vi.spyOn(console, 'log').mockImplementation((m?: unknown) => void stdout.push(String(m)));
  vi.spyOn(console, 'error').mockImplementation((m?: unknown) => void stderr.push(String(m)));
});
afterEach(() => vi.restoreAllMocks());

let n = 0;
interface Result {
  status: number;
  file: string;
  zip: AdmZip | null;
  out: string;
  err: string;
}
async function sanitize(input: string, ...flags: string[]): Promise<Result> {
  const file = path.join(dir, `out-${n++}.docx`);
  stdout.length = 0;
  stderr.length = 0;
  const status = await run(['sanitize', input, file, ...flags]);
  const zip = fs.existsSync(file) ? new AdmZip(fs.readFileSync(file)) : null;
  return { status, file, zip, out: stdout.join('\n'), err: stderr.join('\n') };
}
const doc = (r: Result): string => r.zip!.readAsText('word/document.xml');
const has = (r: Result, name: string): boolean => r.zip!.getEntry(name) !== null;
const revisions = (xml: string): number => (xml.match(/<w:(?:ins|del)[ >]/g) ?? []).length;
const texts = (xml: string): string[] => Array.from(xml.matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</g), m => m[1]);

describe('--revisions keep', () => {
  it('keeps the tracked changes; removes comments; empties authors; removes edit-session tags and the title', async () => {
    const r = await sanitize(WORD_FIXTURE, '--revisions', 'keep', '--comments', 'remove');
    expect(r.status).toBe(0);
    const xml = doc(r);
    expect(revisions(xml)).toBeGreaterThan(0);
    expect(xml).toMatch(/<w:del [^>]*w:author=""/);
    expect(xml).not.toContain('Reviewer');
    expect(xml).not.toMatch(/w:rsid/);
    expect(xml).not.toContain('commentReference');
    expect(r.zip!.getEntries().map(e => e.entryName).filter(name => /comments|people/i.test(name))).toEqual([]);
    const core = r.zip!.readAsText('docProps/core.xml');
    expect(core).not.toContain('Blank Document');
    expect(core).not.toContain('2026-11-08T17:38');
    expect((await validateDocxBuffer(fs.readFileSync(r.file))).errors ?? []).toEqual([]);
  });

  it('the text of every tracked change is unchanged, so the deleted text is still readable (the warning says so)', async () => {
    const input = new AdmZip(WORD_FIXTURE).readAsText('word/document.xml');
    const r = await sanitize(WORD_FIXTURE, '--revisions', 'keep', '--comments', 'remove');
    expect(texts(doc(r))).toEqual(texts(input));
    expect(r.err).toMatch(/tracked changes kept \(\d+ marks\): deleted text is still readable in this file and the revision dates are kept/);
  });

  it('accepts nothing that the plain command accepts: the plain command leaves no tracked change', async () => {
    const plain = await sanitize(WORD_FIXTURE, '--profile', 'recipient');
    expect(revisions(doc(plain))).toBe(0);
    const kept = await sanitize(WORD_FIXTURE, '--revisions', 'keep', '--comments', 'remove');
    expect(revisions(doc(kept))).toBe(revisions(new AdmZip(WORD_FIXTURE).readAsText('word/document.xml')));
  });
});

describe('--comments keep', () => {
  it('keeps the comments; accepts the tracked changes; empties authors; redacts the account id in people.xml', async () => {
    const r = await sanitize(genFile, '--comments', 'keep', '--revisions', 'accept');
    expect(r.status).toBe(0);
    expect(revisions(doc(r))).toBe(0);
    expect(doc(r)).not.toContain(DELETED_EMAIL);
    expect(doc(r)).toContain('commentReference');
    expect(r.zip!.readAsText('word/comments.xml')).toContain(COMMENT_EMAIL);
    expect(r.zip!.readAsText('word/comments.xml')).not.toContain('Alice');
    const people = r.zip!.readAsText('word/people.xml');
    expect(people).not.toContain(ACCOUNT_ID);
    expect(people).not.toContain('Alice');
    expect(r.err).toMatch(/comments kept \(\d+\): the comment dates are kept/);
    expect((await validateDocxBuffer(fs.readFileSync(r.file))).errors ?? []).toEqual([]);
  });

  it('a comment on text that accepting removes goes with that text, as in Word', async () => {
    const r = await sanitize(WORD_FIXTURE, '--comments', 'keep', '--revisions', 'accept');
    expect(r.status).toBe(0);
    expect(doc(r)).not.toContain('commentReference');
    expect((await validateDocxBuffer(fs.readFileSync(r.file))).errors ?? []).toEqual([]);
  });
});

describe('both kept, and the combinations', () => {
  it('keeping both, authors empty, account id gone, file valid', async () => {
    const r = await sanitize(genFile, '--revisions', 'keep', '--comments', 'keep');
    expect(r.status).toBe(0);
    expect(revisions(doc(r))).toBe(2);
    expect(doc(r)).toContain('commentReference');
    expect(doc(r)).not.toContain('Carol');
    expect(r.zip!.readAsText('word/people.xml')).not.toContain(ACCOUNT_ID);
    expect(r.zip!.readAsText('word/comments.xml')).not.toContain('Alice');
    expect((await validateDocxBuffer(fs.readFileSync(r.file))).errors ?? []).toEqual([]);
  });

  it('keeping both touches the properties, authors and tags only: same text, same revisions, same comments', async () => {
    const r = await sanitize(WORD_FIXTURE, '--revisions', 'keep', '--comments', 'keep');
    expect(r.status).toBe(0);
    const input = new AdmZip(WORD_FIXTURE);
    expect(texts(doc(r))).toEqual(texts(input.readAsText('word/document.xml')));
    expect(revisions(doc(r))).toBe(revisions(input.readAsText('word/document.xml')));
    expect((doc(r).match(/<w:commentReference /g) ?? []).length).toBe((input.readAsText('word/document.xml').match(/<w:commentReference /g) ?? []).length);
    expect(has(r, 'word/comments.xml')).toBe(true);
    expect(doc(r)).not.toMatch(/w:rsid/);
    expect(doc(r)).not.toContain('Reviewer');
    expect(r.zip!.readAsText('word/comments.xml')).not.toContain('Reviewer');
  });

  it('revisions kept, text redacted: personal data inside the deleted text is redacted and the revision stays', async () => {
    const r = await sanitize(genFile, '--revisions', 'keep', '--comments', 'remove', '--redact-pii');
    expect(r.status).toBe(0);
    expect(doc(r)).not.toContain(DELETED_EMAIL);
    expect(revisions(doc(r))).toBe(2);
    expect(r.err).toMatch(/tracked changes kept/);
    expect(has(r, 'word/comments.xml')).toBe(false);
  });

  it('comments kept, text redacted: the email inside a kept comment is redacted', async () => {
    const r = await sanitize(genFile, '--comments', 'keep', '--revisions', 'accept', '--redact-pii');
    expect(r.status).toBe(0);
    expect(r.zip!.readAsText('word/comments.xml')).not.toContain(COMMENT_EMAIL);
    expect(r.zip!.readAsText('word/people.xml')).not.toContain(ACCOUNT_ID);
    expect(revisions(doc(r))).toBe(0);
  });

});

describe('the warning counts comments, not their markers', () => {
  it('one comment is reported as one, and three comments as three', async () => {
    expect((await sanitize(genFile, '--comments', 'keep', '--revisions', 'keep')).err).toContain('comments kept (1)');
    const threeComments = (new AdmZip(WORD_FIXTURE).readAsText('word/comments.xml').match(/<w:comment[\s>]/g) ?? []).length;
    expect(threeComments).toBeGreaterThan(1);
    expect((await sanitize(WORD_FIXTURE, '--comments', 'keep', '--revisions', 'keep')).err).toContain(`comments kept (${threeComments})`);
    expect((await sanitize(WORD_FIXTURE, '--profile', 'recipient')).out).toContain(`comments=${threeComments} `);
  });
});
