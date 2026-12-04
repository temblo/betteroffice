import type { DeckTheme, ThemeColorSlot } from '@betteroffice/pptx';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { documentGate, reviewGate, writeGate, type PptxCommandChoice, type PptxCommandEnvironment,
  type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandArgs, PptxCommandId } from './types';

/** The built-in themes, in the order a picker lists them; `api.builtinThemes` holds their colours and fonts. */
export const BUILTIN_THEME_IDS = ['classic', 'slate', 'ocean', 'forest', 'sunset', 'berry', 'paper', 'graphite'] as const;
export const THEME_COLOR_SLOTS: readonly ThemeColorSlot[] = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3',
  'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const THEME_COMMANDS = new Set<PptxCommandId>(['theme', 'themeColor', 'themeFont']);
const MAX_THEME_TEXT = 128;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function themeText(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0 && value.length <= MAX_THEME_TEXT;
}

function color(value: unknown): value is string {
  return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
}

function validTheme(value: unknown): boolean {
  return isRecord(value) && themeText(value.name) && isRecord(value.colors) &&
    THEME_COLOR_SLOTS.every((slot) => color((value.colors as Record<string, unknown>)[slot])) &&
    Object.keys(value.colors).length === THEME_COLOR_SLOTS.length && isRecord(value.fonts) &&
    themeText(value.fonts.major) && themeText(value.fonts.minor);
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  if (!isRecord(args)) return false;
  switch (id) {
    case 'theme':
      return typeof args.builtin === 'string' ? (BUILTIN_THEME_IDS as readonly string[]).includes(args.builtin) &&
        args.theme === undefined : args.builtin === undefined && validTheme(args.theme);
    case 'themeColor':
      return THEME_COLOR_SLOTS.includes(args.slot as ThemeColorSlot) && color(args.color);
    default:
      return (args.slot === 'major' || args.slot === 'minor') && themeText(args.typeface);
  }
}

/** The label key of a built-in theme. */
export function builtinThemeLabel(id: (typeof BUILTIN_THEME_IDS)[number]): TranslationKey {
  return `themes.${id}` as TranslationKey;
}

/** @internal Gates of the theme commands; other ids are left to the built-in gate. */
export function pptxThemeGates(id: PptxCommandId, args: unknown, env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  if (!THEME_COMMANDS.has(id)) return undefined;
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  const theme: DeckTheme | null = env.theme ?? null;
  const gate = writeGate(env) ?? reviewGate(env) ?? (theme ? null : 'unsupported-command');
  switch (id) {
    case 'theme': {
      const options: PptxCommandChoice<'theme'>[] = BUILTIN_THEME_IDS.map((builtin) => ({
        args: { builtin }, label: env.translate(builtinThemeLabel(builtin)) }));
      const value = theme ? { name: theme.name, colors: theme.colors, fonts: theme.fonts } : null;
      return { gate, value, options } as PptxCommandEvaluation;
    }
    case 'themeColor': {
      const colorArgs = args as PptxCommandArgs['themeColor'] | undefined;
      return { gate, value: theme?.colors ?? null, ...(colorArgs && theme
        ? { active: theme.colors[colorArgs.slot]?.toUpperCase() === colorArgs.color.toUpperCase() } : {}) } as PptxCommandEvaluation;
    }
    default: {
      const fontArgs = args as PptxCommandArgs['themeFont'] | undefined;
      return { gate, value: theme?.fonts ?? null, ...(fontArgs && theme
        ? { active: theme.fonts[fontArgs.slot] === fontArgs.typeface } : {}) } as PptxCommandEvaluation;
    }
  }
}
