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

/** The values of an enum field (a choice such as `operation` or `type`) of one action, or `undefined` when the field is absent or is not a choice. */
export function operationChoices(action: string, field: 'operation' | 'type'): string[] | undefined {
  const schema = operationJsonSchema(action) as { properties?: Record<string, Record<string, unknown>>; definitions?: Record<string, Record<string, unknown>> } | undefined;
  let prop = schema?.properties?.[field];
  const ref = typeof prop?.$ref === 'string' ? prop.$ref : Array.isArray(prop?.allOf) && typeof (prop.allOf[0] as { $ref?: unknown })?.$ref === 'string' ? ((prop.allOf[0] as { $ref: string }).$ref) : undefined;
  if (ref) prop = schema?.definitions?.[ref.replace('#/definitions/', '')];
  return Array.isArray(prop?.enum) ? (prop.enum as unknown[]).map(String) : undefined;
}

/**
 * One line that names every action and, for an action that has them, its operations (or, for `insert`, its types). It is the short form of
 * the operation schema that a tool list can carry; `describe_operation` and `astra batch --schema <action>` give the full fields.
 */
export function operationCheatSheet(only?: readonly string[]): string {
  return operationActions()
    .filter((action) => only === undefined || only.includes(action))
    .map((action) => {
      const choices = operationChoices(action, 'operation');
      if (choices) return `${action}(${choices.join('|')})`;
      const types = operationChoices(action, 'type');
      return types ? `${action}(type ${types.join('|')})` : action;
    })
    .join('; ');
}
