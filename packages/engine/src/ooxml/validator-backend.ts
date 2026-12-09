import type { ValidationResult, ValidateOptions } from '@attentionform/ooxml-validator';

export type { ValidationResult, ValidateOptions };

export interface ValidatorBackend {
  readonly name: 'native';
  validateFile(path: string, opts?: ValidateOptions): Promise<ValidationResult>;
  validateBuffer(buf: Buffer, opts?: ValidateOptions): Promise<ValidationResult>;
}

export type ValidatorBackendName = 'native';

let nativeUsed = false;

/**
 * Stops the validator process, if a validation started one, and waits for it to exit. A program that is about to end calls this so that it
 * returns to the shell. It does nothing when no validation ran.
 */
export async function closeNativeValidator(): Promise<void> {
  if (!nativeUsed) return;
  nativeUsed = false;
  const native = await import('@attentionform/ooxml-validator');
  await native.closeDefaultWorker();
}

export const nativeBackend: ValidatorBackend = {
  name: 'native',
  async validateFile(path: string, opts?: ValidateOptions): Promise<ValidationResult> {
    nativeUsed = true;
    const native = await import('@attentionform/ooxml-validator');
    return native.validateFile(path, opts ? { officeVersion: opts.officeVersion } : undefined);
  },
  async validateBuffer(buf: Buffer, opts?: ValidateOptions): Promise<ValidationResult> {
    nativeUsed = true;
    const native = await import('@attentionform/ooxml-validator');
    return native.validateBuffer(buf, opts ? { officeVersion: opts.officeVersion, maxErrors: opts.maxErrors } : undefined);
  },
};

export function getValidatorBackend(_overrideName?: string): ValidatorBackend {
  void _overrideName;
  return nativeBackend;
}
