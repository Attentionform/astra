import { toError } from '../errors';

/**
 * A length as a caller writes it: a whole number, which is twips (a twentieth of a point, 1440 to an inch), or a string with a
 * unit such as `"25.4mm"`, `"1in"`, `"2.5cm"`, `"72pt"` or `"1440tw"`. A fraction or a string without a unit is refused,
 * because it is nearly always a length in another unit, and reading it as twips would give a length near zero.
 */
export type LengthInput = number | string;

const TWIPS_PER_UNIT: Record<string, number> = {
  tw: 1,
  twip: 1,
  twips: 1,
  pt: 20,
  in: 1440,
  inch: 1440,
  inches: 1440,
  '"': 1440,
  mm: 1440 / 25.4,
  cm: 1440 / 2.54,
};

/** The units a length may use, for messages and docs. */
export const LENGTH_UNITS = ['mm', 'cm', 'in', 'pt', 'tw'] as const;

const LENGTH_PATTERN = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*([a-zA-Z"]*)\s*$/;

/** Splits `"25.4mm"` into its number and unit. The unit is empty for a bare number. Null when the text is not a length. */
export function splitLength(text: string): { value: number; unit: string } | null {
  const m = LENGTH_PATTERN.exec(text);
  if (!m) return null;
  return { value: Number(m[1]), unit: m[2].toLowerCase() };
}

/**
 * Converts a length to whole twips; a length with a unit is rounded to the nearest twip. `what` names the field in the error
 * message. Throws `E_VALIDATION` for anything that is not a whole number or a length with a unit.
 */
export function parseLength(input: unknown, what: string): number {
  if (typeof input === 'number') {
    if (!Number.isFinite(input)) {
      throw toError('E_VALIDATION', `${what} must be a finite number, got ${String(input)}`, `pass a number of twips or a length such as "25mm" or "1in"`);
    }
    if (!Number.isInteger(input)) {
      throw toError('E_VALIDATION', `${what} ${input} is not a whole number of twips`, `write the unit, for example "${input}in" or "${input}mm", or a whole number of twips (1440 to an inch)`);
    }
    return input;
  }
  if (typeof input !== 'string') {
    throw toError('E_VALIDATION', `${what} must be a number or a length string, got ${input === null ? 'null' : typeof input}`, `pass a number of twips or a length such as "25mm" or "1in"`);
  }
  const parts = splitLength(input);
  if (!parts) {
    throw toError('E_VALIDATION', `${what} '${input}' is not a length`, `write a number followed by a unit (${LENGTH_UNITS.join(', ')}), for example "25mm" or "1in"`);
  }
  if (parts.unit === '') {
    // Zero is the same length in every unit.
    if (parts.value === 0) return 0;
    throw toError('E_VALIDATION', `${what} '${input}' has no unit`, Math.abs(parts.value) > 30
      ? `write the unit: "${parts.value}tw" for twips, or the length such as "1in" or "25mm"`
      : `write the unit, for example "${parts.value}in" or "${parts.value}mm"`);
  }
  const perUnit = TWIPS_PER_UNIT[parts.unit];
  if (perUnit === undefined) {
    throw toError('E_VALIDATION', `${what} '${input}' has an unknown unit '${parts.unit}'`, `use one of ${LENGTH_UNITS.join(', ')}`);
  }
  return Math.round(parts.value * perUnit);
}

/** Twips to millimetres, to two decimals. For reports. */
export const twipsToMm = (twips: number): number => Math.round((twips / 1440) * 25.4 * 100) / 100;

/** Twips to inches, to three decimals. For reports. */
export const twipsToInches = (twips: number): number => Math.round((twips / 1440) * 1000) / 1000;
