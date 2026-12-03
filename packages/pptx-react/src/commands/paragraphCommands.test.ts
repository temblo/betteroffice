import { describe, expect, test } from 'bun:test';
import { BULLET_STYLES, evaluatePptxCommand, type PptxTextEnvironment } from './evaluate';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { resolvePptxShortcuts } from './shortcuts';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';

const base = testEnvironment().text as PptxTextEnvironment;

function text(overrides: Partial<PptxTextEnvironment>) {
  return testEnvironment({ text: { ...base, ...overrides } });
}

function state<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K] | undefined, overrides: Partial<PptxTextEnvironment> = {}) {
  return evaluatePptxCommand(id, args, text(overrides));
}

describe('paragraph and link commands', () => {
  test('need writable text like other formatting', () => {
    for (const [id, args] of [['bulletList', null], ['numberedList', null], ['listLevel', { direction: 'increase' }],
      ['lineSpacing', { value: { multiple: 1.5 } }], ['spaceBefore', { points: 6 }], ['spaceAfter', { points: 6 }],
      ['highlight', { color: '#ffff00' }], ['link', { target: { kind: 'url', href: 'https://example.com' } }]] as const) {
      expect(evaluatePptxCommand(id, args as never, testEnvironment({ text: null })).disabledReason?.code).toBe('text-selection-required');
      expect(evaluatePptxCommand(id, args as never, testEnvironment({ readOnly: true })).disabledReason?.code).toBe('read-only');
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument).toBe(true);
    }
  });

  test('bullets report the current bullet, mixed lists and their gallery', () => {
    const bulleted = state('bulletList', undefined, { list: { kind: 'bullet', char: '§', font: 'Wingdings' } });
    expect(bulleted).toMatchObject({ enabled: true, active: true, value: { char: '§', font: 'Wingdings' } });
    expect(bulleted.options?.map((option) => option.label)).toEqual([...BULLET_STYLES.map((style) =>
      testEnvironment().translate(style.labelKey)), 'None']);
    expect(bulleted.options?.find((option) => option.args?.bullet?.char === '§')?.state.active).toBe(true);
    expect(state('bulletList', undefined, { list: null })).toMatchObject({ active: 'mixed', value: null });
    expect(state('bulletList', undefined, { list: { kind: 'number', scheme: 'arabicPeriod', startAt: 1 } }))
      .toMatchObject({ active: false, value: null });
    expect(state('bulletList', { bullet: null }, { list: { kind: 'none' } }).active).toBe(true);
    expect(state('bulletList', { bullet: { char: 'ab', font: null } }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('numbering reports its scheme and accepts only autonumber schemes', () => {
    const numbered = state('numberedList', undefined, { list: { kind: 'number', scheme: 'romanUcPeriod', startAt: 1 } });
    expect(numbered).toMatchObject({ active: true, value: 'romanUcPeriod' });
    expect(numbered.options?.some((option) => option.label === 'I. II. III.' && option.state.active)).toBe(true);
    expect(state('numberedList', { scheme: 'decimal' }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('numberedList', { scheme: 'alphaLcParenR', startAt: 0 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('numberedList', { scheme: 'alphaLcParenR', startAt: 3 }).enabled).toBe(true);
  });

  test('list levels stop at the first and ninth level', () => {
    expect(state('listLevel', { direction: 'increase' }, { levels: { min: 8, max: 8 } }).disabledReason?.code)
      .toBe('list-level-boundary');
    expect(state('listLevel', { direction: 'decrease' }, { levels: { min: 0, max: 0 } }).disabledReason?.code)
      .toBe('list-level-boundary');
    expect(state('listLevel', { direction: 'decrease' }, { levels: { min: 0, max: 2 } }).enabled).toBe(true);
    expect(state('listLevel', undefined, { levels: { min: 2, max: 2 } })).toMatchObject({ enabled: true, value: 2 });
    expect(state('listLevel', undefined, { levels: { min: 1, max: 2 } }).value).toBeNull();
  });

  test('spacing reports values and offers presets', () => {
    const spacing = state('lineSpacing', undefined, { lineSpacing: { multiple: 1.15 } });
    expect(spacing.value).toEqual({ multiple: 1.15 });
    expect(spacing.options?.map((option) => option.label)).toEqual(['1.0', '1.15', '1.5', '2.0', '2.5', '3.0']);
    expect(spacing.options?.find((option) => option.state.active)?.label).toBe('1.15');
    expect(state('lineSpacing', { value: { points: 18 } }).enabled).toBe(true);
    expect(state('lineSpacing', { value: { multiple: 0 } }).disabledReason?.code).toBe('invalid-arguments');
    const before = state('spaceBefore', undefined, { spaceBefore: 12 });
    expect(before.value).toBe(12);
    expect(before.options?.find((option) => option.state.active)?.label).toBe('12 pt');
    expect(state('spaceAfter', undefined, { spaceAfter: null }).value).toBeNull();
    expect(state('spaceAfter', { points: 2000 }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('highlight reports none, a colour or mixed text', () => {
    expect(state('highlight', undefined, { highlight: 'none' })).toMatchObject({ active: false, value: null });
    expect(state('highlight', undefined, { highlight: '#FFFF00' })).toMatchObject({ active: true, value: '#FFFF00' });
    expect(state('highlight', undefined, { highlight: null })).toMatchObject({ active: 'mixed', value: null });
    expect(state('highlight', { color: '#ffff00' }, { highlight: '#FFFF00' }).active).toBe(true);
    expect(state('highlight', { color: null }, { highlight: 'none' }).active).toBe(true);
    expect(state('highlight', { color: 'yellow' }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('links need a range or a caret inside a link and refuse unsafe addresses', () => {
    const target = { kind: 'url' as const, href: 'https://example.com/a' };
    expect(state('link', { target }, { kind: 'caret', link: null }).disabledReason?.code).toBe('range-required');
    expect(state('link', { target: null }, { kind: 'caret', link: target })).toMatchObject({ enabled: true });
    expect(state('link', undefined, { link: target })).toMatchObject({ active: true, value: target });
    expect(state('link', undefined, { link: 'mixed' })).toMatchObject({ active: 'mixed', value: null });
    expect(state('link', { target: { kind: 'slide', slideId: 'slide:1' } }).enabled).toBe(true);
    for (const href of ['javascript:alert(1)', 'data:text/html,x', 'example.com']) {
      expect(state('link', { target: { kind: 'url', href } }).disabledReason?.code).toBe('invalid-arguments');
    }
  });

  test('bullets and numbering toggle from host shortcuts', () => {
    const resolved = resolvePptxShortcuts({ bulletList: 'Mod+Shift+L', numberedList: 'Mod+Shift+N' });
    expect(resolved.issues).toEqual([]);
  });
});
