/** The list of section ids goes on the line after the first line of an outline. */
import { describe, expect, it } from 'vitest';
import { withSectionList } from '../src/toon';

const sections = [{ id: 'sec_root' }, { id: 'sec_AAAA0000' }];

describe('withSectionList', () => {
  it('goes after the first line', () => {
    expect(withSectionList('head\nrow\n', sections)).toBe('head\n> sections: 1=sec_root 2=sec_AAAA0000\nrow\n');
  });

  it('goes after a text of one line', () => {
    expect(withSectionList('head', sections)).toBe('head\n> sections: 1=sec_root 2=sec_AAAA0000\n');
  });
});
