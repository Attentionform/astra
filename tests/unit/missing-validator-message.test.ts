/** An install without the validator program says how to get it, not to inspect node ids. */
import { describe, it, expect } from 'vitest';
import { toCliError } from '../../packages/cli/src/cli/errors';

describe('the validator program is not installed', () => {
  it('names the package and the variable', () => {
    const error = toCliError(new Error('Missing optional dependency @attentionform/ooxml-validator-linux-x64 for linux-x64 (x). Underlying error: Cannot find module'));
    expect(error.code).toBe('E_DEPENDENCY');
    expect(error.message).toContain('@attentionform/ooxml-validator-linux-x64');
    expect(error.remedy).toContain('npm install @attentionform/ooxml-validator-linux-x64');
    expect(error.remedy).toContain('OOXML_VALIDATOR_CLI');
  });
});
