import { describe, it, expect, afterAll } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { checkoutCommit, getHistory, initAstraRepo } from '../../packages/engine/src/git';

const dirs: string[] = [];
afterAll(() => dirs.forEach((d) => fs.rmSync(d, { recursive: true, force: true })));
const doc = () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-history-parts-'));
  dirs.push(dir);
  const file = path.join(dir, 'a.docx');
  fs.writeFileSync(file, 'x');
  return file;
};

describe('history of a package with many parts', () => {
  it('records every part, more than one add takes', async () => {
    const file = doc();
    const parts = Object.fromEntries(Array.from({ length: 250 }, (_, i) => [`word/media/image${i}.png`, Buffer.from(`picture ${i}`)]));
    await initAstraRepo(file, '<w:document/>', parts);
    const head = await checkoutCommit(file, (await getHistory(file))[0]!.commitId);
    for (const [name, bytes] of Object.entries(parts)) expect(head.extra.get(name)?.equals(bytes)).toBe(true);
  });

  it('refuses a traversal name before it records anything', async () => {
    const file = doc();
    await expect(initAstraRepo(file, '<w:document/>', { 'word/styles.xml': '<s/>', '../out.xml': '<x/>' })).rejects.toThrow(/Security Violation/);
  });
});
