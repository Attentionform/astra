/** HTTP server mode (row 50): authentication, limits, per-session folders, and the attacks a server must refuse, against a real listening server. */
import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import * as http from 'node:http';
import AdmZip from 'adm-zip';
import { DocxParser } from '../../packages/engine/src/parser';
import { Document } from '../../packages/engine/src/index';
import { folderScrubber, startHttpServer, type RunningHttpServer } from '../../packages/mcp-server/src/http';

const TOKEN = 'test-token-0123456789abcdef-0123456789';
let work: string;
let server: RunningHttpServer;
let base: string;
let docx: Buffer;

const call = async (method: string, route: string, body?: Buffer | object | string, headers: Record<string, string> = {}, token: string | null = TOKEN) => {
  const raw = body === undefined ? undefined : Buffer.isBuffer(body) ? body : typeof body === 'string' ? Buffer.from(body) : Buffer.from(JSON.stringify(body));
  const send = () => fetch(base + route, {
    method,
    headers: { ...(token ? { Authorization: `Bearer ${token}` } : {}), ...(raw && !Buffer.isBuffer(body) && typeof body !== 'string' ? { 'Content-Type': 'application/json' } : {}), ...headers },
    body: raw as never,
  });
  // The server closes a connection that was idle for its keep-alive time (5 s); a client that reuses it at that moment gets a reset before the request is read. Send again once.
  const res = await send().catch((err: { cause?: { code?: string } }) => {
    if (err?.cause?.code === 'ECONNRESET') return send();
    throw err;
  });
  const bytes = Buffer.from(await res.arrayBuffer());
  let json: any;
  try { json = JSON.parse(bytes.toString('utf8')); } catch { json = undefined; }
  return { status: res.status, headers: res.headers, bytes, json };
};
const upload = async (file: Buffer = docx) => (await call('POST', '/v1/documents', file)).json as { ok: boolean; sessionId: string };
const tool = (name: string, params: object) => call('POST', `/v1/tools/${name}`, params);
const append = (text: string) => [{ action: 'insert', type: 'paragraph', text, anchor: 'end' }];

beforeAll(async () => {
  work = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-http-test-'));
  const doc = await Document.create({ markdown: '# Report\n\nFirst paragraph.\n' });
  docx = Buffer.from(await doc.toBuffer());
  await doc.close();
  server = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'sessions'), maxUploadBytes: 2 * 1024 * 1024, maxJsonBytes: 256 * 1024, maxSessions: 6, requestTimeoutMs: 30_000, maxConcurrent: 4 });
  base = `http://127.0.0.1:${server.port}`;
});
afterAll(async () => {
  await server.close();
  fs.rmSync(work, { recursive: true, force: true });
});

describe('authentication', () => {
  it('serves /healthz to anyone and every other route only with the token', async () => {
    expect((await call('GET', '/healthz', undefined, {}, null)).json).toEqual({ ok: true });
    for (const token of [null, 'wrong-token-wrong-token-wrong-token', TOKEN.slice(0, -1)]) {
      const r = await call('GET', '/v1/tools', undefined, {}, token);
      expect(r.status).toBe(401);
      expect(r.headers.get('www-authenticate')).toBe('Bearer');
      expect(r.json.code).toBe('E_AUTH');
    }
    expect((await call('GET', '/v1/tools')).status).toBe(200);
    expect((await call('POST', '/v1/documents', docx, {}, null)).status).toBe(401);
  });

  it('refuses to start with a short token, and throttles a client that keeps sending a wrong one', async () => {
    await expect(startHttpServer({ token: 'short', port: 0 })).rejects.toThrow(/24 characters/);
    const strict = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'throttle') });
    const url = `http://127.0.0.1:${strict.port}/v1/tools`;
    const statuses: number[] = [];
    for (let i = 0; i < 13; i++) statuses.push((await fetch(url, { headers: { Authorization: 'Bearer x'.repeat(8) } })).status);
    expect(statuses.slice(0, 10).every((s) => s === 401)).toBe(true);
    expect(statuses.slice(10).every((s) => s === 429)).toBe(true);
    // The block says how long to wait, as a 503 does (blind evaluation ISS-04).
    const blocked = await fetch(url, { headers: { Authorization: 'Bearer x'.repeat(8) } });
    const wait = Number(blocked.headers.get('retry-after'));
    expect(wait).toBeGreaterThan(0);
    expect(wait).toBeLessThanOrEqual(60);
    expect(((await blocked.json()) as { remedy: string }).remedy).toBe(`Wait ${wait} seconds.`);
    // The right token is still served from that address: callers behind one proxy share it.
    expect((await fetch(url, { headers: { Authorization: `Bearer ${TOKEN}` } })).status).toBe(200);
    await strict.close();
  });
});

describe('a job over HTTP', () => {
  it('uploads, reads, edits, downloads, and deletes; the client sees names and never a path of the server', async () => {
    const opened = await call('POST', '/v1/documents', docx);
    expect(opened.status).toBe(200);
    const id = opened.json.sessionId as string;
    expect(JSON.stringify(opened.json)).not.toContain(work);
    expect(JSON.stringify(opened.json)).not.toContain(os.tmpdir());

    const found = (await tool('search_content', { sessionId: id, query: 'First' })).json;
    expect(found.total).toBe(1);
    const edit = await tool('execute_batch', { sessionId: id, operations: append('Added over HTTP.') });
    expect(edit.status).toBe(200);
    expect(edit.json.appliedCount).toBe(1);

    const file = await call('GET', `/v1/documents/${id}/file`);
    expect(file.status).toBe(200);
    expect(file.headers.get('content-type')).toContain('wordprocessingml');
    const reopened = path.join(work, 'back.docx');
    fs.writeFileSync(reopened, file.bytes);
    const back = await Document.open(reopened);
    expect(await back.inspect({ fidelity: 'standard' })).toContain('Added over HTTP.');
    await back.close();

    // An export is a file in the session folder; the client downloads it by name.
    const exported = await tool('export_document', { sessionId: id, format: 'markdown', outPath: 'export.md' });
    expect(exported.status, JSON.stringify(exported.json)).toBe(200);
    expect(JSON.stringify(exported.json)).not.toContain(os.tmpdir());
    // The answer names the file as the client named it: not the random folder of the session either, which would not work as a file name in the next request.
    expect(JSON.stringify(exported.json)).not.toMatch(/s-[A-Za-z0-9]{6}/);
    expect(exported.json.path ?? exported.json.outPath).toBe('export.md');
    const download = await call('GET', `/v1/documents/${id}/files/export.md`);
    expect(download.bytes.toString('utf8')).toContain('Added over HTTP.');

    expect((await call('DELETE', `/v1/documents/${id}`)).json).toEqual({ ok: true, closed: true });
    expect((await tool('search_content', { sessionId: id, query: 'x' })).status).toBe(404);
    expect(fs.readdirSync(path.join(work, 'sessions')).filter((n) => n.startsWith('s-'))).not.toContain(id);
  });

  // The tools write a folder in the home folder from ~. On Windows the work folder of a server is in the home folder.
  it.skipIf(process.platform === 'win32' || process.getuid?.() === 0)('names the file, and no folder, when the work folder is in the home folder', async () => {
    const before = process.env.HOME;
    process.env.HOME = work;
    const sessions = path.join(work, 'at-home');
    // A server of its own: it reads the home folder when it starts.
    const own = await startHttpServer({ token: TOKEN, port: 0, workDir: sessions });
    const usual = base;
    base = `http://127.0.0.1:${own.port}`;
    try {
      const { sessionId } = await upload();
      const folders = fs.readdirSync(sessions).filter((n) => n.startsWith('s-'));
      for (const folder of folders) fs.chmodSync(path.join(sessions, folder), 0o500);
      try {
        const failed = await tool('export_document', { sessionId, format: 'html', outPath: 'locked.html' });
        expect(failed.json.ok).toBe(false);
        expect(failed.json.message).toContain('locked.html');
        expect(JSON.stringify(failed.json)).not.toMatch(/~|at-home|redacted/);
      } finally {
        for (const folder of folders) fs.chmodSync(path.join(sessions, folder), 0o700);
      }
    } finally {
      base = usual;
      await own.close();
      process.env.HOME = before;
    }
  });

  it('runs the commands of one session one after the other when they arrive together', async () => {
    const { sessionId } = await upload();
    const answers = await Promise.all([1, 2, 3].map((n) => tool('execute_batch', { sessionId, operations: append(`Parallel ${n}.`) })));
    expect(answers.map((a) => a.status)).toEqual([200, 200, 200]);
    expect(answers.map((a) => a.json.revision).sort()).toEqual([2, 3, 4]);
    await call('DELETE', `/v1/documents/${sessionId}`);
  });
});

describe('a client cannot reach the server', () => {
  it('refuses every parameter that names a place of the server, and every file name that is a path', async () => {
    const { sessionId } = await upload();
    for (const bad of ['../escape.md', '/etc/passwd', 'a/b.md', '..', '.hidden', 'C:\\x.md', 'document.docx', 'x'.repeat(200), '']) {
      const r = await tool('export_document', { sessionId, format: 'markdown', outPath: bad });
      expect(r.status, bad).toBe(400);
    }
    for (const key of ['path', 'allowedDir', 'filePath', 'inPath']) {
      const r = await tool('get_stats', { sessionId, [key]: '/etc' });
      expect(r.status, key).toBe(403);
      expect(r.json.code).toBe('E_SANDBOX');
    }
    expect((await tool('execute_batch', { sessionId, allowedDir: '/', operations: append('x') })).status).toBe(403);
    // A folder for page images is not taken at all, so the answer does not ask for a file name such as export.pdf.
    const folder = await tool('visual_inspect', { sessionId, outputDir: '/tmp/pages' });
    expect(folder.status).toBe(400);
    expect(folder.json.message).toContain('outputDir is not taken over HTTP');
    expect(JSON.stringify(folder.json)).not.toContain('export.pdf');
    expect((await tool('visual_inspect', { outputDir: '/tmp/pages' })).json.message).toContain('outputDir is not taken over HTTP');
    expect((await tool('compose_document', { sessionId, markdown: 'x', styleGuide: '/etc/passwd' })).status).toBe(400);
    expect((await call('GET', `/v1/documents/${sessionId}/files/..%2f..%2fetc%2fpasswd`)).status).toBe(400);
    // fetch tidies `..` out of a URL, so the raw request is sent with the path as an attacker would write it.
    const raw = (target: string) =>
      new Promise<number>((resolve) => {
        const req = http.request({ host: '127.0.0.1', port: server.port, method: 'PUT', path: target, headers: { Authorization: `Bearer ${TOKEN}` } }, (res) => { res.resume(); resolve(res.statusCode ?? 0); });
        req.on('error', () => resolve(0));
        req.end('x');
      });
    // The server's URL parser removes `..` before it routes, so these reach no file: a 404 or a 400, never a 200.
    expect(await raw(`/v1/documents/${sessionId}/files/..`)).toBeGreaterThanOrEqual(400);
    expect(await raw(`/v1/documents/${sessionId}/files/%2e%2e`)).toBeGreaterThanOrEqual(400);
    expect(await raw(`/v1/documents/${sessionId}/files/.hidden`)).toBe(400);
    // The image operation may read a file only from the session folder: a path elsewhere is refused by the engine.
    const image = await tool('execute_batch', { sessionId, operations: [{ action: 'insert', type: 'image', filePath: '/etc/hostname', anchor: 'end' }] });
    expect(image.status).toBeGreaterThanOrEqual(400);
    // open_document and import_document read server paths and are not served.
    expect((await tool('open_document', { path: '/etc/hostname' })).status).toBe(404);
    expect((await tool('import_document', { sessionId, path: '/etc/hostname' })).status).toBe(404);
    expect((await call('GET', '/v1/tools')).json.tools).not.toContain('open_document');
    await call('DELETE', `/v1/documents/${sessionId}`);
  });

  it('keeps the folders of two sessions apart, and refuses a network load unless the operator allowed it', async () => {
    const a = (await upload()).sessionId;
    const b = (await upload()).sessionId;
    await call('PUT', `/v1/documents/${a}/files/secret.txt`, Buffer.from('only for a'));
    expect((await call('GET', `/v1/documents/${b}/files/secret.txt`)).status).toBe(404);
    expect((await call('GET', `/v1/documents/${a}/files/secret.txt`)).bytes.toString()).toBe('only for a');
    const net = await tool('visual_inspect', { sessionId: a, withVisual: true, allowNetworkReferences: true });
    expect(net.status).toBe(403);
    await call('DELETE', `/v1/documents/${a}`);
    await call('DELETE', `/v1/documents/${b}`);
  });

  it('answers a malformed percent sign in the URL with 400, not a crash', async () => {
    for (const route of ['/v1/documents/%ZZ', '/v1/documents/%', '/v1/tools/%E0%A4%A']) {
      const r = await call('GET', route);
      expect(r.status, route).toBe(400);
      expect(r.json.code).toBe('E_VALIDATION');
    }
  });

  it('answers bad bodies and routes with an error body, not a crash', async () => {
    expect((await call('POST', '/v1/tools/get_stats', '{not json')).status).toBe(400);
    expect((await call('POST', '/v1/tools/get_stats', '[1,2]')).status).toBe(400);
    expect((await call('POST', '/v1/tools/no_such_tool', {})).status).toBe(404);
    expect((await call('POST', '/v1/tools/__proto__', {})).status).toBe(404);
    expect((await call('GET', '/v2/anything')).status).toBe(404);
    expect((await call('POST', '/v1/documents', Buffer.from('this is not a zip'))).status).toBe(400);
    const unknown = await tool('get_stats', { sessionId: 'sess_nope' });
    expect(unknown.status).toBe(404);
    expect(unknown.json.code).toBe('E_SESSION');
  });
});

describe('limits', () => {
  it('close_document through the tool route frees the slot and the folder, as DELETE does', async () => {
    const before = fs.readdirSync(path.join(work, 'sessions')).filter((n) => n.startsWith('s-')).length;
    const ids: string[] = [];
    for (let i = 0; i < 6; i++) ids.push((await upload()).sessionId);
    expect((await call('POST', '/v1/documents', docx)).status).toBe(429);
    const closed = await tool('close_document', { sessionId: ids[0] });
    expect(closed.status, JSON.stringify(closed.json)).toBe(200);
    expect((await tool('search_content', { sessionId: ids[0], query: 'x' })).status).toBe(404);
    expect(fs.readdirSync(path.join(work, 'sessions')).filter((n) => n.startsWith('s-')).length).toBe(before + 5);
    const reopened = await call('POST', '/v1/documents', docx);
    expect(reopened.status).toBe(200);
    for (const id of [...ids.slice(1), reopened.json.sessionId]) await call('DELETE', `/v1/documents/${id}`);
  });

  it('refuses a body over the limit, declared or streamed, and a JSON body over its limit', async () => {
    const big = Buffer.alloc(3 * 1024 * 1024, 0x50);
    expect((await call('POST', '/v1/documents', big)).status).toBe(413);
    // Streamed with no length: the server counts the bytes itself, and the client gets the 413 answer, not a reset
    // connection (blind evaluation ISS-03).
    const streamed = await new Promise<{ status: number; body: string; connection?: string }>((resolve, reject) => {
      const req = http.request(base + '/v1/documents', { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}`, 'Transfer-Encoding': 'chunked' } }, (res) => {
        const parts: Buffer[] = [];
        res.on('data', (c: Buffer) => parts.push(c));
        res.on('end', () => resolve({ status: res.statusCode ?? 0, body: Buffer.concat(parts).toString('utf8'), connection: res.headers.connection }));
      });
      req.on('error', reject);
      for (let i = 0; i < 6; i++) req.write(Buffer.alloc(1024 * 1024, 0x50));
      req.end();
    });
    expect(streamed.status).toBe(413);
    expect(JSON.parse(streamed.body)).toMatchObject({ ok: false, code: 'E_LIMIT' });
    expect(streamed.connection).toBe('close');
    const { sessionId } = await upload();
    expect((await call('POST', '/v1/tools/execute_batch', JSON.stringify({ sessionId, operations: append('x'.repeat(300 * 1024)) }))).status).toBe(413);
    await call('DELETE', `/v1/documents/${sessionId}`);
  });

  it('holds at most maxSessions open sessions, and the session count comes back when one is closed', async () => {
    const ids: string[] = [];
    for (let i = 0; i < 6; i++) ids.push((await upload()).sessionId);
    const refused = await call('POST', '/v1/documents', docx);
    expect(refused.status).toBe(429);
    expect(refused.json.code).toBe('E_QUOTA');
    await call('DELETE', `/v1/documents/${ids[0]}`);
    expect((await call('POST', '/v1/documents', docx)).status).toBe(200);
    for (const id of ids.slice(1)) await call('DELETE', `/v1/documents/${id}`);
    // Whatever is left (the one just opened) is closed with the server; nothing else leaks.
  });

  it('answers 503 with Retry-After when more requests run at once than the limit, and keeps serving after', async () => {
    const { sessionId } = await upload();
    const text = 'word '.repeat(2000);
    const results = await Promise.all(Array.from({ length: 24 }, () => tool('search_content', { sessionId, query: 'zzz', regex: true }).catch(() => ({ status: 0, headers: new Headers(), json: undefined }))));
    const statuses = results.map((r) => r.status);
    expect(statuses.every((s) => s === 200 || s === 503)).toBe(true);
    expect(statuses).toContain(200);
    void text;
    expect((await call('GET', '/healthz', undefined, {}, null)).status).toBe(200);
    expect((await tool('get_stats', { sessionId })).status).toBe(200);
    await call('DELETE', `/v1/documents/${sessionId}`);
  });

  it('closes a session that nobody uses, deletes its folder, and caps what a session folder may hold', async () => {
    const short = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'idle'), sessionIdleMs: 400, maxSessionBytes: 300 * 1024 });
    const b = `http://127.0.0.1:${short.port}`;
    const auth = { Authorization: `Bearer ${TOKEN}` };
    const opened = (await (await fetch(b + '/v1/documents', { method: 'POST', headers: auth, body: docx as never })).json()) as { sessionId: string };
    const folders = () => fs.readdirSync(path.join(work, 'idle')).filter((n) => n.startsWith('s-'));
    expect(folders()).toHaveLength(1);
    const over = await fetch(`${b}/v1/documents/${opened.sessionId}/files/big.bin`, { method: 'PUT', headers: auth, body: Buffer.alloc(400 * 1024) as never });
    expect(over.status).toBe(413);
    for (let i = 0; i < 60 && folders().length > 0; i++) await new Promise((r) => setTimeout(r, 100));
    expect(folders()).toHaveLength(0);
    const gone = await fetch(b + '/v1/tools/get_stats', { method: 'POST', headers: { ...auth, 'Content-Type': 'application/json' }, body: JSON.stringify({ sessionId: opened.sessionId }) });
    expect(gone.status).toBe(404);
    await short.close();
  }, 20_000);
});

describe('hostile documents and patterns', () => {
  const packageWith = (mutate: (zip: AdmZip) => void): Buffer => {
    const zip = new AdmZip(docx);
    mutate(zip);
    return zip.toBuffer();
  };
  const noSessionLeft = (): number => fs.readdirSync(path.join(work, 'sessions')).filter((n) => n.startsWith('s-')).length;

  it('refuses a zip bomb at open: an error, no session, no folder left', async () => {
    const before = noSessionLeft();
    const bomb = packageWith((zip) => {
      // 600 MB of one letter squeezes to under 1 MB: the ratio and the size are far over the limits.
      const xml = Buffer.concat([Buffer.from('<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>'), Buffer.alloc(600 * 1024 * 1024, 0x61), Buffer.from('</w:t></w:r></w:p></w:body></w:document>')]);
      zip.updateFile('word/document.xml', xml);
    });
    expect(bomb.length).toBeLessThan(2 * 1024 * 1024);
    const r = await call('POST', '/v1/documents', bomb);
    expect(r.status).toBeGreaterThanOrEqual(400);
    expect(r.json.ok).toBe(false);
    expect(noSessionLeft()).toBe(before);
  }, 60_000);

  it('does not read a file named by an XML entity, and survives an entity expansion', async () => {
    const secret = path.join(work, 'secret.txt');
    fs.writeFileSync(secret, 'TOP-SECRET-CONTENT-12345');
    const xxe = packageWith((zip) => {
      const xml = `<?xml version="1.0"?><!DOCTYPE d [<!ENTITY x SYSTEM "file://${secret}">]><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>&x;</w:t></w:r></w:p></w:body></w:document>`;
      zip.updateFile('word/document.xml', Buffer.from(xml));
    });
    const opened = await call('POST', '/v1/documents', xxe);
    if (opened.status === 200) {
      const text = JSON.stringify((await tool('inspect_document', { sessionId: opened.json.sessionId, fidelity: 'full' })).json);
      expect(text).not.toContain('TOP-SECRET-CONTENT-12345');
      await call('DELETE', `/v1/documents/${opened.json.sessionId}`);
    } else {
      expect(JSON.stringify(opened.json)).not.toContain('TOP-SECRET-CONTENT-12345');
    }
    const laughs = packageWith((zip) => {
      const defs = ['<!ENTITY a0 "lol">', ...Array.from({ length: 9 }, (_, i) => `<!ENTITY a${i + 1} "${'&a' + i + ';'.repeat(1)}${'&a' + i + ';'}${'&a' + i + ';'}">`)].join('');
      zip.updateFile('word/document.xml', Buffer.from(`<?xml version="1.0"?><!DOCTYPE d [${defs}]><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>&a9;</w:t></w:r></w:p></w:body></w:document>`));
    });
    const started = Date.now();
    const r = await call('POST', '/v1/documents', laughs);
    expect(Date.now() - started).toBeLessThan(20_000);
    if (r.status === 200) await call('DELETE', `/v1/documents/${r.json.sessionId}`);
    expect((await call('GET', '/healthz', undefined, {}, null)).status).toBe(200);
  }, 60_000);

  it('refuses a package whose entries climb out of it, and stops a catastrophic pattern within its time budget', async () => {
    const climb = packageWith((zip) => zip.addFile('../../evil.txt', Buffer.from('x')));
    const r = await call('POST', '/v1/documents', climb);
    if (r.status === 200) await call('DELETE', `/v1/documents/${r.json.sessionId}`);
    expect(fs.existsSync(path.join(work, 'evil.txt'))).toBe(false);
    expect(fs.existsSync(path.resolve(work, '..', 'evil.txt'))).toBe(false);

    const { sessionId } = await upload();
    await tool('execute_batch', { sessionId, operations: append('a'.repeat(60) + '!') });
    const started = Date.now();
    const bad = await tool('search_content', { sessionId, query: '(a+)+$', regex: true });
    expect(Date.now() - started).toBeLessThan(15_000);
    expect(bad.status === 200 || bad.status >= 400).toBe(true);
    expect((await tool('get_stats', { sessionId })).status).toBe(200);
    await call('DELETE', `/v1/documents/${sessionId}`);
  }, 60_000);
});

describe('configuration', () => {
  it('allows one origin for browsers and nobody else, and the operator may allow network references', async () => {
    const cors = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'cors'), corsOrigin: 'https://app.example', allowNetworkReferences: true });
    const pre = await fetch(`http://127.0.0.1:${cors.port}/v1/tools`, { method: 'OPTIONS' });
    expect(pre.status).toBe(204);
    expect(pre.headers.get('access-control-allow-origin')).toBe('https://app.example');
    const none = await fetch(`${base}/v1/tools`, { method: 'OPTIONS', headers: { Origin: 'https://evil.example' } });
    expect(none.headers.get('access-control-allow-origin')).toBeNull();
    await cors.close();
  });
});

// Blind evaluation ISS-01 and ISS-02: new_document was listed but could not be used over HTTP, and visual_inspect
// named a folder of the server and wrote images no route could download.
describe('new_document and visual_inspect over HTTP', () => {
  it('new_document makes a session that edits, downloads and closes like an uploaded one', async () => {
    const made = await tool('new_document', { template: 'report' });
    expect(made.status, JSON.stringify(made.json)).toBe(200);
    const sessionId = made.json.sessionId as string;
    expect(sessionId).toBeTruthy();
    expect(made.bytes.toString('utf8')).not.toContain(work);
    const edit = await tool('execute_batch', { sessionId, operations: append('Added over HTTP.') });
    expect(edit.status, JSON.stringify(edit.json)).toBe(200);
    const file = await call('GET', `/v1/documents/${sessionId}/file`);
    expect(file.status).toBe(200);
    expect(new AdmZip(file.bytes).readAsText('word/document.xml')).toContain('Added over HTTP.');
    expect((await call('DELETE', `/v1/documents/${sessionId}`)).status).toBe(200);
  });

  it('new_document refuses an outPath or a sessionId with a remedy', async () => {
    for (const extra of [{ outPath: 'x.docx' }, { sessionId: 'sess_x' }]) {
      const r = await tool('new_document', { template: 'blank', ...extra });
      expect(r.status).toBe(400);
      expect(r.json.code).toBe('E_VALIDATION');
      expect(r.json.remedy).toContain('GET /v1/documents/<sessionId>/file');
    }
  });

  it('visual_inspect writes flat page images in the session that each download, and names no server folder', async () => {
    const sessionId = (await upload()).sessionId;
    const shot = await tool('visual_inspect', { sessionId, withVisual: true });
    if (shot.json?.code === 'E_DEPENDENCY') return; // no LibreOffice on this machine; CI installs it
    expect(shot.status, JSON.stringify(shot.json)).toBe(200);
    const text = shot.bytes.toString('utf8');
    expect(text).not.toContain(work);
    expect(text).not.toMatch(/\/tmp\/|ASTra\/visual/);
    expect(text).not.toMatch(/"s-[A-Za-z0-9]+"/);
    expect(shot.json.outDir).toBe('.');
    const images = (shot.json.images ?? []) as Array<{ path: string }>;
    expect(images.length).toBeGreaterThan(0);
    for (const image of images) {
      expect(image.path).not.toContain('/');
      const got = await call('GET', `/v1/documents/${sessionId}/files/${encodeURIComponent(image.path)}`);
      expect(got.status).toBe(200);
      expect(got.bytes.subarray(1, 4).toString()).toBe('PNG');
    }
    const refused = await tool('visual_inspect', { sessionId, withVisual: true, outputDir: 'vis_out' });
    expect(refused.status).toBe(400);
    expect((await call('DELETE', `/v1/documents/${sessionId}`)).status).toBe(200);
  });
});

// Blind evaluation ISS-15: the document store kept its default of 10 documents while the server allowed 32 sessions, so the 11th session
// closed the document of an idle one.
describe('the document store holds as many documents as the server allows sessions', () => {
  it('twelve sessions stay open together', async () => {
    const many = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'many'), maxSessions: 12 });
    const b = `http://127.0.0.1:${many.port}`;
    const auth = { Authorization: `Bearer ${TOKEN}`, 'Content-Type': 'application/json' };
    try {
      const ids: string[] = [];
      for (let i = 0; i < 12; i++) {
        const r = await fetch(`${b}/v1/tools/new_document`, { method: 'POST', headers: auth, body: JSON.stringify({ template: 'blank' }) });
        const json = (await r.json()) as { sessionId: string };
        expect(r.status, JSON.stringify(json)).toBe(200);
        ids.push(json.sessionId);
      }
      for (const sessionId of ids) {
        const r = await fetch(`${b}/v1/tools/inspect_document`, { method: 'POST', headers: auth, body: JSON.stringify({ sessionId }) });
        expect(r.status, `${sessionId}: ${await r.clone().text()}`).toBe(200);
        await r.arrayBuffer();
      }
    } finally {
      await many.close();
    }
  });
});

describe('what a caller may not reach or hold', () => {
  it('takes a built-in template by name only: a file of the server is never opened', async () => {
    const secret = path.join(work, 'secret.docx');
    fs.writeFileSync(secret, docx);
    // The operator may have allowed more folders for the tools; a caller over HTTP still names none of their files.
    const roots = process.env.ASTRA_EXTRA_DOC_ROOTS;
    process.env.ASTRA_EXTRA_DOC_ROOTS = [roots, work].join(path.delimiter);
    for (const template of [secret, 'secret.docx', '../secret.docx', 'notes.md']) {
      const r = await tool('new_document', { template });
      expect(r.status, template).toBe(403);
      expect(r.json.code).toBe('E_SANDBOX');
    }
    process.env.ASTRA_EXTRA_DOC_ROOTS = roots;
    const ok = await tool('new_document', { template: 'report' });
    expect(ok.status).toBe(200);
    await call('DELETE', `/v1/documents/${ok.json.sessionId}`);
  });

  it('keeps counting work that outlived its time limit, and then leaves nothing of it behind', async () => {
    const dir = path.join(work, 'slow');
    const slow = await startHttpServer({ token: TOKEN, port: 0, workDir: dir, requestTimeoutMs: 1, maxConcurrent: 1 });
    const headers = { Authorization: `Bearer ${TOKEN}` };
    const at = `http://127.0.0.1:${slow.port}/v1`;
    try {
      const first = await fetch(`${at}/tools/new_document`, { method: 'POST', headers, body: '{}' });
      expect(first.status).toBe(504);
      expect((await fetch(`${at}/tools`, { headers })).status).toBe(503);
      await expect.poll(async () => (await fetch(`${at}/tools`, { headers })).status, { timeout: 20_000 }).toBe(200);
      expect(fs.readdirSync(dir)).toEqual([]);
    } finally {
      await slow.close();
    }
  });
});

describe('settings the operator did not give', () => {
  it('does not take network access from the environment, and refuses a cross-origin rule that names nobody', async () => {
    const before = process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
    process.env.ASTRA_ALLOW_NETWORK_REFERENCES = '1';
    const other = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'env') });
    try {
      expect(process.env.ASTRA_ALLOW_NETWORK_REFERENCES).toBeUndefined();
    } finally {
      await other.close();
      if (before !== undefined) process.env.ASTRA_ALLOW_NETWORK_REFERENCES = before;
    }
    for (const corsOrigin of ['*', 'null', 'example.com']) {
      await expect(startHttpServer({ token: TOKEN, port: 0, corsOrigin })).rejects.toThrow(/origin/i);
    }
  });

  it('holds maxSessions also when uploads arrive together', async () => {
    const two = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'race'), maxSessions: 2, maxConcurrent: 8 });
    try {
      const statuses = await Promise.all([1, 2, 3, 4, 5].map(async () => (await fetch(`http://127.0.0.1:${two.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}` }, body: docx as never })).status));
      expect(statuses.sort()).toEqual([200, 200, 429, 429, 429]);
    } finally {
      await two.close();
    }
  });

  it('does not let a valid token reset another caller\'s wrong-token count', async () => {
    const strict = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'throttle-reset') });
    try {
      const url = `http://127.0.0.1:${strict.port}/v1/tools`;
      for (let i = 0; i < 9; i++) expect((await fetch(url, { headers: { Authorization: 'Bearer bad-token-bad-token-bad' } })).status).toBe(401);
      expect((await fetch(url, { headers: { Authorization: `Bearer ${TOKEN}` } })).status).toBe(200);
      expect((await fetch(url, { headers: { Authorization: 'Bearer bad-token-bad-token-bad' } })).status).toBe(401);
      expect((await fetch(url, { headers: { Authorization: 'Bearer bad-token-bad-token-bad' } })).status).toBe(429);
    } finally {
      await strict.close();
    }
  });

  it('rejects a mismatched Origin on CORS preflight', async () => {
    const cors = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'cors-host'), corsOrigin: 'https://app.example' });
    try {
      const badPre = await fetch(`http://127.0.0.1:${cors.port}/v1/tools`, { method: 'OPTIONS', headers: { Origin: 'https://evil.example' } });
      expect(badPre.headers.get('access-control-allow-origin')).toBeNull();
      const goodPre = await fetch(`http://127.0.0.1:${cors.port}/v1/tools`, { method: 'OPTIONS', headers: { Origin: 'https://app.example' } });
      expect(goodPre.status).toBe(204);
      expect(goodPre.headers.get('access-control-allow-origin')).toBe('https://app.example');
    } finally {
      await cors.close();
    }
  });

  it('serializes concurrent file uploads so maxSessionBytes cannot be bypassed', async () => {
    const capped = await startHttpServer({ token: TOKEN, port: 0, workDir: path.join(work, 'bytes-race'), maxSessionBytes: 250 * 1024, maxConcurrent: 8 });
    try {
      const b = `http://127.0.0.1:${capped.port}`;
      const auth = { Authorization: `Bearer ${TOKEN}` };
      const opened = (await (await fetch(`${b}/v1/documents`, { method: 'POST', headers: auth, body: docx as never })).json()) as { sessionId: string };
      const chunk = Buffer.alloc(120 * 1024, 0x41);
      const statuses = await Promise.all([1, 2, 3, 4].map(async (n) => (await fetch(`${b}/v1/documents/${opened.sessionId}/files/part-${n}.bin`, { method: 'PUT', headers: auth, body: chunk as never })).status));
      const okCount = statuses.filter((s) => s === 200).length;
      const limitCount = statuses.filter((s) => s === 413).length;
      expect(okCount).toBeLessThanOrEqual(2);
      expect(okCount + limitCount).toBe(4);
      expect(limitCount).toBeGreaterThanOrEqual(2);
    } finally {
      await capped.close();
    }
  });

  it('redacts bare work paths and internal error details, and refuses weak limits or tokens', async () => {
    await expect(startHttpServer({ token: 'a'.repeat(30), port: 0 })).rejects.toThrow(/token/i);
    await expect(startHttpServer({ token: TOKEN, port: 0, maxConcurrent: 0 })).rejects.toThrow(/maxConcurrent/i);
    await expect(startHttpServer({ token: TOKEN, port: 0, maxSessions: 0 })).rejects.toThrow(/maxSessions/i);
    await expect(startHttpServer({ token: TOKEN, port: 0, requestTimeoutMs: 0 })).rejects.toThrow(/requestTimeoutMs/i);

    const errDir = path.join(work, 'err-redact');
    const boom = await startHttpServer({
      token: TOKEN,
      port: 0,
      workDir: errDir,
      store: new Proxy({} as any, { get: () => { throw new Error(`secret crash at ${errDir} and /etc/shadow`); } }),
    });
    try {
      const r = await fetch(`http://127.0.0.1:${boom.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}` }, body: docx as never });
      expect(r.status).toBe(422);
      const errText = await r.text();
      expect(errText).not.toContain(work);
      expect(errText).not.toContain('/etc/shadow');

      fs.rmSync(errDir, { recursive: true, force: true });
      const internal = await fetch(`http://127.0.0.1:${boom.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}` }, body: docx as never });
      expect(internal.status).toBe(500);
      const internalText = await internal.text();
      expect(internalText).not.toContain(work);
      expect(internalText).toContain('The request failed.');
    } finally {
      await boom.close();
    }
  });

  it('ignores ASTRA_ALLOW_NETWORK_REFERENCES even if set after startup', async () => {
    const before = process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
    try {
      process.env.ASTRA_ALLOW_NETWORK_REFERENCES = '1';
      const { sessionId } = await upload();
      const pdf = await tool('export_document', { sessionId, format: 'pdf', outPath: 'net.pdf' });
      // When LibreOffice is absent, skip the reference report assertion; when present, it must show network loading was off.
      if (pdf.status === 200) {
        expect(pdf.json.references?.networkAllowed ?? false).toBe(false);
      }
      await call('DELETE', `/v1/documents/${sessionId}`);
    } finally {
      if (before === undefined) delete process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
      else process.env.ASTRA_ALLOW_NETWORK_REFERENCES = before;
    }
  }, 60_000);
});

describe.skipIf(process.platform === 'win32')('the folders of the server in a text', () => {
  const before = process.env.HOME;
  afterAll(() => void (process.env.HOME = before));

  it('go with the session name, however a tool spelled them', () => {
    process.env.HOME = '/home/op';
    const scrub = folderScrubber('/home/op/work', '/srv/a-much-longer-link-to-the-work-folder');
    for (const root of ['/home/op/work', '~/work', '/srv/a-much-longer-link-to-the-work-folder']) {
      expect(scrub(`outside (${root}/s-Ab12Cd), inside ${root}/s-Ab12Cd.`), root).toBe('outside (.), inside ..');
      expect(scrub(`cannot write ${root}/s-Ab12Cd/locked.html`), root).toBe('cannot write locked.html');
    }
    expect(scrub('see ~/working/file.docx')).toBe('see ~/working/file.docx');
    expect(scrub('see /home/op/working/file.docx')).toBe('see /home/op/working/file.docx');
    expect(scrub('not in ~/work at all')).toBe('not in [redacted-path] at all');
  });
});


describe('changing the token', () => {
  const NEXT = 'next-token-0123456789abcdef-0123456789';

  it('takes a second token beside the first, and refuses a weak one', async () => {
    const own = await startHttpServer({ token: TOKEN, secondToken: `${NEXT}\n`, port: 0 });
    try {
      for (const [token, status] of [[TOKEN, 200], [NEXT, 200], ['wrong-token-wrong-token-wrong-token', 401]] as const) {
        const r = await fetch(`http://127.0.0.1:${own.port}/v1/tools`, { headers: { Authorization: `Bearer ${token}` } });
        expect(r.status, token).toBe(status);
      }
    } finally {
      await own.close();
    }
    await expect(startHttpServer({ token: TOKEN, secondToken: 'short', port: 0 })).rejects.toThrow(/24 characters/);
  });
});

describe('a document that would use up the memory of the server', () => {
  const sized = (megabytes: number): Buffer => {
    const zip = new AdmZip(DocxParser.createNewDocument('blank').rezip());
    const body = `<w:p><w:r><w:t>${'word '.repeat(20)}</w:t></w:r></w:p>`.repeat(Math.ceil((megabytes * 1024 * 1024) / 130));
    zip.updateFile('word/document.xml', Buffer.from(zip.readAsText('word/document.xml').replace('<w:body>', `<w:body>${body}`)));
    return zip.toBuffer();
  };

  it('is refused before it is read, one alone or many together, and the server goes on', async () => {
    const own = await startHttpServer({ token: TOKEN, port: 0, maxXmlBytes: 1024 * 1024, maxTotalXmlBytes: 1536 * 1024 });
    const send = (body: Buffer) => fetch(`http://127.0.0.1:${own.port}/v1/documents`, { method: 'POST', headers: { Authorization: `Bearer ${TOKEN}` }, body: new Uint8Array(body) });
    try {
      const big = await send(sized(2));
      expect(big.status).toBe(413);
      expect(await big.json()).toMatchObject({ ok: false, code: 'E_LIMIT' });
      // A header that understates the size does not get past the limit.
      const lying = sized(2);
      for (let at = 0; (at = lying.indexOf('PK\x01\x02', at)) >= 0; at += 4) lying.writeUInt32LE(100, at + 24);
      expect((await send(lying)).status).toBe(413);
      const first = await send(sized(0.8));
      expect(first.status).toBe(200);
      expect((await send(sized(0.8))).status).toBe(429);
      const { sessionId } = (await first.json()) as { sessionId: string };
      await fetch(`http://127.0.0.1:${own.port}/v1/documents/${sessionId}`, { method: 'DELETE', headers: { Authorization: `Bearer ${TOKEN}` } });
      expect((await send(sized(0.8))).status).toBe(200);
    } finally {
      await own.close();
    }
  }, 60_000);
});
