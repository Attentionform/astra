/** No assistant turns on loading from the network by itself: not through the toolkit, nor through a request scoped for an agent. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { PassThrough } from 'node:stream';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';
import { runWorker } from '../../packages/mcp-server/src/index';

const ARGS = { sessionId: 'sess_x', format: 'pdf', allowNetworkReferences: true };
let dir: string;
let before: string | undefined;

beforeEach(() => {
  dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'astra-gate-')));
  before = process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
  delete process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
});

afterEach(() => {
  if (before === undefined) delete process.env.ASTRA_ALLOW_NETWORK_REFERENCES;
  else process.env.ASTRA_ALLOW_NETWORK_REFERENCES = before;
  fs.rmSync(dir, { recursive: true, force: true });
});

/** Sends one request to a worker and returns its response. */
const ask = async (message: Record<string, unknown>): Promise<string> => {
  const [input, output] = [new PassThrough(), new PassThrough()];
  const finished = runWorker({ input, output });
  let said = '';
  const answered = new Promise<void>((done) => output.on('data', (chunk) => ((said += String(chunk)), said.includes('"type":"response"') && done())));
  input.write(`${JSON.stringify(message)}\n`);
  await answered;
  input.end();
  await finished;
  return said;
};

describe('allowNetworkReferences from an assistant', () => {
  it('is refused by the toolkit unless the operator allowed it', async () => {
    const toolkit = createAgentToolkit({ roots: [dir], profile: 'full' });
    const refused = await toolkit.call('export_document', { ...ARGS });
    expect(JSON.stringify(refused)).toContain('ASTRA_ALLOW_NETWORK_REFERENCES');
    process.env.ASTRA_ALLOW_NETWORK_REFERENCES = '1';
    expect(JSON.stringify(await toolkit.call('export_document', { ...ARGS }))).not.toContain('ASTRA_ALLOW_NETWORK_REFERENCES');
  });

  it('is refused by the worker for a request scoped to an agent, and not for the program that holds the document', async () => {
    fs.mkdirSync(path.join(dir, 'a'));
    const request = { id: '1', method: 'export_document', params: ARGS };
    expect(await ask({ ...request, onlyRoots: [] })).toContain('ASTRA_ALLOW_NETWORK_REFERENCES');
    expect(await ask(request)).not.toContain('ASTRA_ALLOW_NETWORK_REFERENCES');
  }, 30_000);
});
