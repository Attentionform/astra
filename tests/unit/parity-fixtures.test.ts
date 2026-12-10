/** Cross-language parity (row 45): the cases of tests/parity/cases.json, which python/tests/test_parity.py runs too, must give the same documents. */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Document, BatchError, validateDocxBuffer } from '../../packages/engine/src/index';

interface Step { do: string; [key: string]: unknown }
interface Case { name: string; markdown: string; steps: Step[]; rows: string[][] }
const CASES = (JSON.parse(readFileSync(join(__dirname, '../parity/cases.json'), 'utf8')) as { cases: Case[] }).cases;

const FLAGS = /\s*\|\s*(\[[^\]]*\])?\s*$/;
/** [style, text] for each row of `inspect`: the first five columns are fixed, the rest is the text and the flags. */
async function rows(doc: Document): Promise<string[][]> {
  const out: string[][] = [];
  for (const line of (await doc.inspect({ fidelity: 'compact' })).split('\n')) {
    const parts = line.split(' | ');
    if (parts.length >= 6 && /^\d+$/.test(parts[1].trim())) out.push([parts[4].trim(), parts.slice(5).join(' | ').replace(FLAGS, '').trim()]);
  }
  return out;
}

/** `{search: q}` stands for the id of the first hit of q, in any operation. */
async function resolve(doc: Document, value: unknown): Promise<unknown> {
  if (Array.isArray(value)) return Promise.all(value.map((v) => resolve(doc, v)));
  if (value && typeof value === 'object') {
    const keys = Object.keys(value);
    if (keys.length === 1 && keys[0] === 'search') {
      const found = await doc.search((value as { search: string }).search);
      return found.hits[0].nodeId;
    }
    const out: Record<string, unknown> = {};
    for (const k of keys) out[k] = await resolve(doc, (value as Record<string, unknown>)[k]);
    return out;
  }
  return value;
}

describe('the cases that Python runs too', () => {
  for (const testCase of CASES) {
    it(testCase.name, async () => {
      const doc = await Document.create({ markdown: testCase.markdown });
      for (const step of testCase.steps) {
        switch (step.do) {
          case 'replace_text':
            await doc.replaceText(step.find as string, step.text as string);
            break;
          case 'add_paragraph':
            await doc.addParagraph(step.text as string);
            break;
          case 'add_heading':
            await doc.addHeading(step.text as string, { level: step.level as number });
            break;
          case 'table':
            await doc.table(step.rows as string[][], step.headers ? { headers: step.headers as string[] } : {});
            break;
          case 'delete_search':
            await doc.delete((await doc.search(step.query as string)).hits[0].nodeId as string);
            break;
          case 'batch': {
            const result = (await doc.batch((await resolve(doc, step.operations)) as never)) as unknown as Record<string, unknown>;
            if (step.result) for (const [k, v] of Object.entries(step.result as Record<string, unknown>)) expect(result[k], k).toEqual(v);
            break;
          }
          case 'search_total':
            expect((await doc.search(step.query as string, (step.options ?? {}) as never)).total, JSON.stringify(step)).toBe(step.total);
            break;
          case 'expect_error': {
            const before = await rows(doc);
            let caught: unknown;
            try {
              await doc.batch(step.operations as never);
            } catch (err) {
              caught = err;
            }
            expect(caught, 'the batch must fail').toBeInstanceOf(BatchError);
            expect((caught as BatchError).code).toBe(step.code);
            expect(await rows(doc)).toEqual(before);
            break;
          }
          default:
            throw new Error(`unknown step ${step.do}`);
        }
      }
      expect(await rows(doc)).toEqual(testCase.rows);
      expect((await validateDocxBuffer(await doc.toBuffer())).ok, 'every case ends in a file that passes the Office schema').toBe(true);
      await doc.close();
    });
  }
});
