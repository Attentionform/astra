import { z } from 'zod';
import { operationActions, operationChoices, operationExamples, operationJsonSchema } from '@attentionform/astra-engine/internal';
import { invalidInput } from '../lib/mcp/errors';
import { PARITY_DESCRIPTIONS } from '../lib/mcp/descriptions';

/**
 * `describe_operation`: every field of one action of `execute_batch`, from the schema that checks the operations, with examples.
 * The tool list carries `execute_batch` in a short form (the action names and their operations), and this tool is the long form, so the list stays small and no
 * field is lost. It reads no document and needs no session.
 */
export const DescribeOperationSchema = z
  .object({
    action: z.enum(operationActions() as [string, ...string[]]),
  })
  .strict();

export const DESCRIBE_OPERATION_DESCRIPTION = PARITY_DESCRIPTIONS.describe_operation;

export async function handleDescribeOperation(_store: unknown, args: unknown): Promise<unknown> {
  const parsed = DescribeOperationSchema.safeParse(args);
  if (!parsed.success) return invalidInput(`describe_operation: ${parsed.error.issues[0]?.message ?? 'invalid input'}. The actions are: ${operationActions().join(', ')}.`);
  const { action } = parsed.data;
  const examples = Object.fromEntries(Object.entries(operationExamples()).filter(([key]) => key === action || key.startsWith(`${action}_`)));
  const operations = operationChoices(action, 'operation');
  const types = operationChoices(action, 'type');
  return {
    ok: true as const,
    action,
    ...(operations ? { operations } : {}),
    ...(types ? { types } : {}),
    schema: operationJsonSchema(action),
    examples,
  };
}
