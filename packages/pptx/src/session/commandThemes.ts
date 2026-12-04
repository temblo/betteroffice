import type { PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import type { ThemeColorSlot, ThemeDefinition, ThemeFontSlot } from '../types';

export const THEME_COLOR_SLOTS: readonly ThemeColorSlot[] = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3',
  'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
export const MAX_THEME_TEXT = 128;
const COLOR = /^#?[0-9a-f]{6}$/i;

function plainObject(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function themeText(value: unknown, text: (value: unknown, limit?: number) => value is string): value is string {
  return text(value, MAX_THEME_TEXT) && value.trim().length > 0;
}

/** Whether `value` is a whole theme the engine takes. */
export function validThemeDefinition(value: unknown, text: (value: unknown, limit?: number) => value is string): value is ThemeDefinition {
  if (!plainObject(value, ['name', 'colors', 'fonts']) || !themeText(value.name, text)) return false;
  const { colors, fonts } = value;
  return plainObject(colors, THEME_COLOR_SLOTS) && THEME_COLOR_SLOTS.every((slot) =>
    typeof colors[slot] === 'string' && COLOR.test(colors[slot] as string)) &&
    plainObject(fonts, ['major', 'minor']) && themeText(fonts.major, text) && themeText(fonts.minor, text);
}

/**
 * The invocation of a theme method, `null` for a refused one, `undefined` for other methods.
 * Built-in ids are checked against the ones the engine ships.
 */
export function prepareTheme(handle: PresentationHandle, mutation: PresentationCommandMutation,
  text: (value: unknown, limit?: number) => value is string): (() => unknown) | null | undefined {
  const { method, args } = mutation;
  switch (method) {
    case 'applyTheme': {
      const [theme] = args as unknown[];
      return args.length === 1 && validThemeDefinition(theme, text) ? () => handle.applyTheme(theme) : null;
    }
    case 'applyBuiltinTheme': {
      const [id] = args as unknown[];
      return args.length === 1 && typeof id === 'string' && handle.builtinThemes().some((theme) => theme.id === id)
        ? () => handle.applyBuiltinTheme(id) : null;
    }
    case 'setThemeColor': {
      const [slot, color] = args as unknown[];
      return args.length === 2 && THEME_COLOR_SLOTS.includes(slot as ThemeColorSlot) && typeof color === 'string' &&
        COLOR.test(color) ? () => handle.setThemeColor(slot as ThemeColorSlot, color) : null;
    }
    case 'setThemeFont': {
      const [slot, typeface] = args as unknown[];
      return args.length === 2 && (slot === 'major' || slot === 'minor') && themeText(typeface, text)
        ? () => handle.setThemeFont(slot as ThemeFontSlot, typeface) : null;
    }
    default:
      return undefined;
  }
}
