/**
 * The field list of the operations, made from the schema that checks them: every field of every action, with its type, whether it is needed,
 * and the allowed values. `astra batch --schema <action>` and the MCP tool `describe_operation` print it, so nothing is written twice.
 */
import { z } from 'zod';
import { OperationSchema } from './operation-schema';

const options = (): Array<{ shape: { action: { value: unknown } } }> => (OperationSchema as unknown as { options: Array<{ shape: { action: { value: unknown } } }> }).options;

/** The names of the actions, in the order of the schema. */
export function operationActions(): string[] {
  return options().map((o) => String(o.shape.action.value));
}

/**
 * The JSON Schema (draft 7) of one action, or `undefined` when there is no such action. The result lists every field, marks the
 * required ones, and holds the allowed values of every choice, including the sub-operations of an action such as `table` or `field`.
 */
export function operationJsonSchema(action: string): Record<string, unknown> | undefined {
  const option = options().find((o) => String(o.shape.action.value) === action);
  if (!option) return undefined;
  const raw = z.toJSONSchema(option as unknown as z.ZodType, { target: 'draft-7', io: 'input', reused: 'ref' }) as Record<string, unknown>;
  delete raw.$schema;
  if (raw.definitions && Object.keys(raw.definitions as Record<string, unknown>).length === 0) delete raw.definitions;
  return raw;
}
