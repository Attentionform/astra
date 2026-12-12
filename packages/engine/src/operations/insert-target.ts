import { toError } from '../errors';

/**
 * Refuses a `target` on an insert of a picture or a chart. `anchor` says where the new object goes; `target` names an object that exists.
 * Only the body can take one, so a header or footer target must not end in the body without a word.
 */
export function assertInsertTarget(kind: 'picture' | 'chart', target: unknown): void {
  if (target === undefined || target === 'body') return;
  if (target === 'header' || target === 'footer') {
    throw toError('E_VALIDATION', `a ${kind} cannot be put in a ${String(target)} yet; target '${String(target)}' is refused`, `omit target to insert the ${kind} in the body.`);
  }
  throw toError(
    'E_VALIDATION',
    `target '${String(target).slice(0, 60)}' has no meaning when a ${kind} is inserted`,
    'pass anchor to say where it goes; target names an existing one.'
  );
}
