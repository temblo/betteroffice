import type { SlideBackgroundSummary } from '@betteroffice/pptx';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { documentGate, reviewGate, writeGate, type PptxCommandChoice, type PptxCommandEnvironment,
  type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandArgs, PptxCommandId, PptxSlideBackground, PptxSlideBackgroundValue, PptxSlideSize } from './types';

/** The slides and deck the slide design commands read. */
export interface PptxDesignEnvironment {
  /** The slides the commands act on: the host's selection, or the current slide. */
  slides: readonly PptxDesignSlide[];
  /** Every slide in deck order. */
  all: readonly PptxDesignSlide[];
  sections: readonly { id: string; name: string }[];
  layouts: readonly { partPath: string; name: string | null; masterPartPath: string | null }[];
  /** EMU, and `p:sldSz/@type`. */
  size: { width: number; height: number; type: string | null };
  /** The masters and layouts are shown in place of the slides. */
  masterView: boolean;
}

export interface PptxDesignSlide {
  id: string;
  layoutPartPath: string | null;
  hidden: boolean;
  sectionId: string | null;
  background: SlideBackgroundSummary | null;
}

const DESIGN_COMMANDS = new Set<PptxCommandId>(['slideLayout', 'slideBackground', 'hideSlide', 'addSection', 'renameSection',
  'removeSection', 'moveSection', 'slideSize', 'editMaster']);
/** Commands on slides that do not apply to masters and layouts. */
const SLIDE_COMMANDS = new Set<PptxCommandId>([...DESIGN_COMMANDS, 'insertSlide', 'deleteSlide', 'duplicateSlide',
  'slideshow', 'proposalAccept', 'proposalsPanel']);
export const EMU_PER_POINT = 12_700;
export const MAX_SECTION_NAME = 255;
/** PowerPoint's slide size presets in EMU, with their `p:sldSz/@type`. */
export const SLIDE_SIZES: readonly { size: Exclude<PptxSlideSize, object>; width: number; height: number;
  type: string | null; labelKey: TranslationKey }[] = [
  { size: 'widescreen', width: 12_192_000, height: 6_858_000, type: null, labelKey: 'commands.slideSizes.widescreen' },
  { size: 'standard', width: 9_144_000, height: 6_858_000, type: 'screen4x3', labelKey: 'commands.slideSizes.standard' },
  { size: 'wide', width: 9_144_000, height: 5_715_000, type: 'screen16x10', labelKey: 'commands.slideSizes.wide' },
  { size: 'a4', width: 9_906_000, height: 6_858_000, type: 'A4', labelKey: 'commands.slideSizes.a4' },
];
export const SLIDE_BACKGROUNDS: readonly { background: PptxSlideBackground; labelKey: TranslationKey }[] = [
  { background: { kind: 'inherit' }, labelKey: 'commands.backgrounds.inherit' },
  { background: { kind: 'color', color: '#FFFFFF' }, labelKey: 'commands.backgrounds.white' },
  { background: { kind: 'color', color: '#000000' }, labelKey: 'commands.backgrounds.black' },
];
const MIN_POINTS = 72;
const MAX_POINTS = 4032;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function hex(value: unknown): value is string {
  return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
}

function ids(value: unknown): boolean {
  return value === undefined || Array.isArray(value) && value.length > 0 && new Set(value).size === value.length &&
    value.every((id) => typeof id === 'string');
}

function sectionName(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0 && [...value].length <= MAX_SECTION_NAME;
}

/** A slide size's EMU and type. */
export function slideSizeEmu(size: PptxSlideSize): { widthEmu: number; heightEmu: number; sizeType?: string } {
  if (typeof size === 'object') {
    return { widthEmu: Math.round(size.widthPt * EMU_PER_POINT), heightEmu: Math.round(size.heightPt * EMU_PER_POINT) };
  }
  const preset = SLIDE_SIZES.find((entry) => entry.size === size)!;
  return { widthEmu: preset.width, heightEmu: preset.height, ...(preset.type ? { sizeType: preset.type } : {}) };
}

function validSize(value: unknown): value is PptxSlideSize {
  if (typeof value === 'string') return SLIDE_SIZES.some((entry) => entry.size === value);
  return isRecord(value) && [value.widthPt, value.heightPt].every((points) => typeof points === 'number' &&
    Number.isFinite(points) && points >= MIN_POINTS && points <= MAX_POINTS);
}

function validBackground(value: unknown): value is PptxSlideBackground {
  if (!isRecord(value)) return false;
  switch (value.kind) {
    case 'inherit': return true;
    case 'color': return hex(value.color);
    case 'gradient': return hex(value.from) && hex(value.to) &&
      (value.angle === undefined || typeof value.angle === 'number' && Number.isFinite(value.angle));
    case 'picture': return typeof value.contentType === 'string' && value.bytes instanceof ArrayBuffer && value.bytes.byteLength > 0;
    default: return false;
  }
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  switch (id) {
    case 'slideLayout': return isRecord(args) && typeof args.layoutPartPath === 'string' && ids(args.slideIds);
    case 'slideBackground': return isRecord(args) && validBackground(args.background) && ids(args.slideIds) &&
      (args.all === undefined || typeof args.all === 'boolean');
    case 'hideSlide': return args === null || isRecord(args) && typeof args.hidden === 'boolean' && ids(args.slideIds);
    case 'addSection': return isRecord(args) && (args.name === undefined || sectionName(args.name)) &&
      (args.slideId === undefined || typeof args.slideId === 'string');
    case 'renameSection': return isRecord(args) && sectionName(args.name) &&
      (args.sectionId === undefined || typeof args.sectionId === 'string');
    case 'removeSection': return isRecord(args) && (args.sectionId === undefined || typeof args.sectionId === 'string');
    case 'moveSection': return isRecord(args) && Number.isSafeInteger(args.index) && (args.index as number) >= 0 &&
      (args.sectionId === undefined || typeof args.sectionId === 'string');
    case 'slideSize': return isRecord(args) && validSize(args.size) &&
      (args.mode === undefined || args.mode === 'scale' || args.mode === 'keep');
    case 'editMaster': return args === null || isRecord(args) && typeof args.enabled === 'boolean';
    default: return false;
  }
}

/** The slides a command names, or the environment's selection; `null` when one is not a slide. */
export function designTargets(design: PptxDesignEnvironment, slideIds: readonly string[] | undefined): PptxDesignSlide[] | null {
  if (!slideIds) return [...design.slides];
  const found = slideIds.map((id) => design.all.find((slide) => slide.id === id));
  return found.every(Boolean) ? found as PptxDesignSlide[] : null;
}

function backgroundValue(slide: PptxDesignSlide): PptxSlideBackgroundValue {
  const background = slide.background;
  if (!background || background.kind === 'none') return { kind: 'inherit' };
  if (background.kind === 'color') return { kind: 'color', color: background.color?.toUpperCase() ?? null };
  return { kind: background.kind };
}

function same<T>(values: readonly T[]): T | null {
  const [first] = values;
  return values.length && values.every((value) => JSON.stringify(value) === JSON.stringify(first)) ? first! : null;
}

function sizeValue(design: PptxDesignEnvironment): PptxSlideSize {
  const preset = SLIDE_SIZES.find((entry) => entry.width === design.size.width && entry.height === design.size.height);
  return preset ? preset.size : {
    widthPt: Math.round(design.size.width / EMU_PER_POINT * 100) / 100,
    heightPt: Math.round(design.size.height / EMU_PER_POINT * 100) / 100,
  };
}

function sectionOf(design: PptxDesignEnvironment, sectionId: string | undefined) {
  const id = sectionId ?? design.slides[0]?.sectionId ?? null;
  const index = design.sections.findIndex((section) => section.id === id);
  return index < 0 ? null : { ...design.sections[index]!, index };
}

/**
 * @internal Gates, values and options of the slide design commands, and `master-view` for the
 * slide commands while the masters are shown, the background aside, which there sets the shown
 * master's or layout's; other ids are left to the built-in gate.
 */
export function pptxDesignGates(id: PptxCommandId, args: unknown,
  env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  const design = env.design;
  if (!SLIDE_COMMANDS.has(id) || !design) return undefined;
  if (design.masterView && id !== 'editMaster' && id !== 'slideBackground') return { gate: documentGate(env) ?? 'master-view' };
  if (!DESIGN_COMMANDS.has(id)) return undefined;
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  const write = writeGate(env) ?? reviewGate(env);
  const t = env.translate;
  const result = <K extends PptxCommandId>(evaluation: PptxCommandEvaluation<K>) =>
    evaluation as unknown as PptxCommandEvaluation;
  switch (id) {
    case 'slideLayout': {
      const slideArgs = args as PptxCommandArgs['slideLayout'] | undefined;
      const targets = designTargets(design, slideArgs?.slideIds);
      const masterOf = (path: string | null) => design.layouts.find((layout) => layout.partPath === path)?.masterPartPath ?? null;
      const master = targets?.[0] ? masterOf(targets[0].layoutPartPath) : null;
      const options: PptxCommandChoice<'slideLayout'>[] = design.layouts
        .filter((layout) => layout.masterPartPath === master)
        .map((layout) => ({ args: { layoutPartPath: layout.partPath }, label: layout.name ?? layout.partPath }));
      const value = targets ? same(targets.map((slide) => slide.layoutPartPath)) : null;
      const gate = write ?? (targets?.length ? null : 'slide-required') ??
        (slideArgs && (!targets!.every((slide) => masterOf(slide.layoutPartPath) === masterOf(slideArgs.layoutPartPath)) ||
          !design.layouts.some((layout) => layout.partPath === slideArgs.layoutPartPath)) ? 'invalid-layout' : null);
      return result<'slideLayout'>({ gate, value, options,
        active: slideArgs ? value === slideArgs.layoutPartPath : undefined });
    }
    case 'slideBackground': {
      const backgroundArgs = args as PptxCommandArgs['slideBackground'] | undefined;
      const targets = backgroundArgs?.all ? [...design.all] : designTargets(design, backgroundArgs?.slideIds);
      const value = targets?.length ? same(targets.map(backgroundValue)) : null;
      const options: PptxCommandChoice<'slideBackground'>[] = SLIDE_BACKGROUNDS.map((entry) => ({
        args: { background: entry.background }, label: t(entry.labelKey) }));
      const wanted = backgroundArgs?.background;
      return result<'slideBackground'>({ gate: write ?? (targets?.length ? null : 'slide-required'), value, options,
        active: wanted && value ? wanted.kind === 'color' && value.kind === 'color'
          ? wanted.color.toUpperCase() === value.color : wanted.kind === 'inherit' && value.kind === 'inherit' : undefined });
    }
    case 'hideSlide': {
      const hideArgs = args as PptxCommandArgs['hideSlide'] | undefined;
      const targets = designTargets(design, hideArgs?.slideIds);
      const hidden = targets?.map((slide) => slide.hidden) ?? [];
      const value = same(hidden);
      const hiding = hideArgs?.hidden ?? !hidden.every(Boolean);
      const targeted = new Set(targets?.map((slide) => slide.id));
      const hidesEvery = hiding && design.all.every((slide) => slide.hidden || targeted.has(slide.id));
      return result<'hideSlide'>({ gate: write ?? (targets?.length ? null : 'slide-required') ??
        (hidesEvery ? 'last-slide' : null), value, active: value === null ? hidden.length ? 'mixed' : false : value });
    }
    case 'addSection': {
      const sectionArgs = args as PptxCommandArgs['addSection'] | undefined;
      const slide = sectionArgs?.slideId ?? design.slides[0]?.id;
      return { gate: write ?? (slide && design.all.some((entry) => entry.id === slide) ? null : 'slide-required') };
    }
    case 'renameSection':
    case 'removeSection':
    case 'moveSection': {
      const sectionArgs = args as { sectionId?: string; index?: number } | undefined;
      const section = sectionOf(design, sectionArgs?.sectionId);
      const gate = write ?? (section ? null : 'section-required') ??
        (id === 'moveSection' && sectionArgs?.index !== undefined && sectionArgs.index >= design.sections.length
          ? 'invalid-arguments' : null);
      return result<'renameSection' | 'moveSection'>({ gate,
        value: id === 'renameSection' ? section?.name ?? null : id === 'moveSection' ? section?.index ?? null : undefined } as never);
    }
    case 'slideSize': {
      const value = sizeValue(design);
      const options: PptxCommandChoice<'slideSize'>[] = SLIDE_SIZES.map((entry) => ({
        args: { size: entry.size }, label: t(entry.labelKey) }));
      const sizeArgs = args as PptxCommandArgs['slideSize'] | undefined;
      return result<'slideSize'>({ gate: write, value, options,
        active: sizeArgs ? JSON.stringify(sizeArgs.size) === JSON.stringify(value) : undefined });
    }
    case 'editMaster': {
      const masterArgs = args as PptxCommandArgs['editMaster'] | undefined;
      return result<'editMaster'>({ gate: masterArgs?.enabled === false || design.masterView && masterArgs === null
        ? documentGate(env) : documentGate(env) ?? reviewGate(env), value: design.masterView, active: design.masterView });
    }
    default: return undefined;
  }
}
