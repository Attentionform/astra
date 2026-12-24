import { describe, it, expect } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { callLate } from '../../../tests/helpers/mcp-lives';

const CLI_JS = path.resolve(__dirname, '..', 'dist', 'cli.js');

describe('astra mcp', () => {
  it('serves for as long as its input is open, and ends with 0 when the input ends', async () => {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'astra-mcp-lives-'));
    try {
      const { replies, status } = await callLate(process.execPath, [CLI_JS], folder);
      expect(replies).not.toContain('"isError":true');
      expect(status).toBe(0);
    } finally {
      fs.rmSync(folder, { recursive: true, force: true });
    }
  }, 60_000);
});
