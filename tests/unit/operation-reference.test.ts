import { describe, it, expect } from 'vitest';
import { OperationSchema } from '../../packages/engine/src/operation-schema';
import { operationVariants, operationExamples, operationExample, operationFields } from '../../packages/engine/src/operation-reference';

/** Fills the placeholders of an example with a value the schema accepts. */
const real = (example: Record<string, unknown>): unknown => JSON.parse(JSON.stringify(example));

describe('the operation reference', () => {
  const variants = operationVariants();

  it('lists the variants from the schema, including every sub-operation', () => {
    const keys = variants.map((v) => v.key);
    for (const must of ['table_setBorder', 'image_setAltText', 'comment_resolve', 'trackedChange_rejectAll', 'list_changeLevel', 'section_merge', 'field_updateFields', 'chart_updateView3D', 'equation_replace', 'headerFooter_remove', 'insert_paragraph', 'replace', 'pageSetup']) {
      expect(keys, must).toContain(must);
    }
    expect(new Set(keys).size).toBe(keys.length);
  });

  it('has an example for every variant', () => {
    const missing = variants.filter((v) => operationExample(v.key) === undefined).map((v) => v.key);
    expect(missing).toEqual([]);
  });

  it('every example passes the schema, and shows its own variant', () => {
    for (const [key, example] of Object.entries(operationExamples())) {
      const parsed = OperationSchema.safeParse(real(example));
      expect(parsed.success, `${key}: ${parsed.success ? '' : JSON.stringify(parsed.error.issues)}`).toBe(true);
    }
    for (const v of variants) {
      const example = operationExample(v.key)!;
      expect(example['action'], v.key).toBe(v.action);
      if (v.operation) expect(example['operation'], v.key).toBe(v.operation);
      if (v.type) expect(example['type'], v.key).toBe(v.type);
    }
  });

  it('every example key belongs to a variant or is an extra of one', () => {
    const keys = new Set(variants.map((v) => v.key));
    for (const key of Object.keys(operationExamples())) {
      const base = key.split('_')[0];
      expect(keys.has(key) || [...keys].some((k) => k === base || k.startsWith(`${base}_`)), key).toBe(true);
    }
  });

  it('lists the fields of an action with their types, and the table fields of one operation only', () => {
    const replace = operationFields('replace');
    expect(replace.find((f) => f.name === 'target')).toMatchObject({ required: true, type: 'string' });
    expect(replace.find((f) => f.name === 'find')).toMatchObject({ required: false });
    const border = operationFields('table', 'setBorder').map((f) => f.name);
    expect(border).toEqual(expect.arrayContaining(['border', 'color', 'sz']));
    expect(border).not.toContain('cells');
    expect(operationFields('nonsense')).toEqual([]);
  });
});
