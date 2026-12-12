/** Looking at style guides: list them, see what one sets, and start a new one (A21). */
import { describe, it, expect } from 'vitest';
import { describeStyleGuide, listStyleGuides, starterStyleGuide } from '../../packages/engine/src/style-guide/describe';
import { parseStyleGuide } from '../../packages/engine/src/style-guide/parser';

const set = (ref: string): Record<string, string> =>
  Object.fromEntries(describeStyleGuide(ref).settings.filter((s) => s.value !== undefined).map((s) => [`${s.section}.${s.key}`, s.value!]));

describe('listStyleGuides', () => {
  it('names every bundled guide with one sentence', () => {
    const guides = listStyleGuides();
    expect(guides.map((g) => g.name)).toEqual(['corporate', 'default', 'legal', 'technical']);
    for (const guide of guides) expect(guide.summary).toMatch(/^[^<\n]{10,200}[.!?]$/);
  });
});

describe('describeStyleGuide', () => {
  it('shows what a guide sets and what each key changes', () => {
    const values = set('corporate');
    expect(values['Palette.Primary']).toBe('#1E3A8A');
    expect(values['Typography.Heading Font']).toBe('Cambria');
    expect(values['Typography.Heading 1']).toBe('#1E3A8A, bold');
    expect(values['Layout.Margin']).toBe('standard');
    for (const setting of describeStyleGuide('corporate').settings) expect(setting.does.length).toBeGreaterThan(5);
  });

  it('shows the built-in guide as setting nothing, with what composed tables take', () => {
    const guide = describeStyleGuide('default');
    expect(guide.settings.filter((s) => s.value !== undefined)).toEqual([]);
    expect(guide.settings.find((s) => s.section === 'Tables' && s.key === 'Header Fill')!.applies).toBe('#1E3A8A');
  });

  it.each(['corporate', 'legal', 'technical'])('reads %s without a warning', (name) => {
    expect(describeStyleGuide(name).warnings).toEqual([]);
    expect(Object.keys(set(name)).length).toBeGreaterThan(5);
  });
});

describe('starterStyleGuide', () => {
  it('reads without a warning', () => {
    const { warnings, config } = parseStyleGuide(starterStyleGuide());
    expect(warnings).toEqual([]);
    expect(config.explicit).toEqual(['palette.primary', 'palette.secondary', 'typography.fontfamily', 'typography.headingfont']);
  });

  it('has every key in it: turning all of them on reads without a warning and sets each one', () => {
    const all = starterStyleGuide().replace(/^<!-- (- .*) -->$/gm, '$1');
    const { warnings, config } = parseStyleGuide(all);
    expect(warnings).toEqual([]);
    expect(config.explicit).toHaveLength(describeStyleGuide('default').settings.length);
  });
});
