import { describe, expect, test } from 'bun:test';
import { evaluatePptxCommand } from './evaluate';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { BUILTIN_THEME_IDS } from './themeGates';
import { testEnvironment } from './testing';

const theme = {
  partPath: 'ppt/theme/theme1.xml', name: 'Office Theme',
  colors: { dk1: '#000000', lt1: '#FFFFFF', dk2: '#44546A', lt2: '#E7E6E6', accent1: '#4472C4', accent2: '#ED7D31',
    accent3: '#A5A5A5', accent4: '#FFC000', accent5: '#5B9BD5', accent6: '#70AD47', hlink: '#0563C1', folHlink: '#954F72' },
  fonts: { major: 'Calibri Light', minor: 'Calibri' },
};

describe('theme commands', () => {
  test('list the built-in themes and report the deck theme', () => {
    const state = evaluatePptxCommand('theme', undefined, testEnvironment({ theme }));
    expect(state.enabled).toBe(true);
    expect(state.value).toEqual({ name: theme.name, colors: theme.colors, fonts: theme.fonts });
    expect(state.options?.map((option) => option.label)).toEqual(['Classic', 'Slate', 'Ocean', 'Forest', 'Sunset', 'Berry',
      'Paper', 'Graphite']);
    expect(state.options?.map((option) => option.args)).toEqual(BUILTIN_THEME_IDS.map((builtin) => ({ builtin })));
    expect(PPTX_COMMAND_DESCRIPTORS.theme.mutatesDocument).toBe(true);
  });

  test('take a whole theme, one colour or one font, and refuse bad ones', () => {
    const env = testEnvironment({ theme });
    expect(evaluatePptxCommand('theme', { theme: { name: 'Mine', colors: theme.colors, fonts: theme.fonts } }, env).enabled).toBe(true);
    expect(evaluatePptxCommand('themeColor', { slot: 'accent1', color: '#4472c4' }, env)).toMatchObject({ enabled: true, active: true });
    expect(evaluatePptxCommand('themeFont', { slot: 'major', typeface: 'Georgia' }, env)).toMatchObject({ enabled: true, active: false });
    for (const [id, args] of [
      ['theme', { builtin: 'nope' }],
      ['theme', { theme: { name: 'Mine', colors: { accent1: '#000000' }, fonts: theme.fonts } }],
      ['themeColor', { slot: 'accent7', color: '#000000' }],
      ['themeColor', { slot: 'accent1', color: 'blue' }],
      ['themeFont', { slot: 'body', typeface: 'Georgia' }],
    ] as const) expect(evaluatePptxCommand(id, args as never, env).disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('themeColor', { slot: 'accent1', color: '#000000' }, testEnvironment({ theme, readOnly: true }))
      .disabledReason?.code).toBe('read-only');
  });
});
