import type { PresentationHandle } from '../wasm/loader';
import { presentationMetadata } from '../wasm/loader';
import type { DeckSnapshot, SlideBackground, SlideSize, SlideSizeMode } from '../types';
import type { PresentationCommandMutation } from './commandProtocol';

const MAX_SECTION_NAME = 255;
const MAX_PICTURE_BASE64 = Math.ceil(40 * 1024 * 1024 / 3) * 4;
const PICTURE_TYPES = ['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp'];
const MIN_EXTENT = 914_400;
const MAX_EXTENT = 51_206_400;
const SIZE_TYPES = ['screen4x3', 'letter', 'A4', '35mm', 'overhead', 'banner', 'custom', 'ledger', 'A3', 'B4ISO', 'B5ISO',
  'B4JIS', 'B5JIS', 'hagakiCard', 'screen16x9', 'screen16x10'];
const DESIGN_METHODS = new Set(['setSlidesLayout', 'setSlideHidden', 'setSlidesHidden', 'setSlideBackground',
  'setSlidesBackground', 'addSection', 'renameSection', 'removeSection', 'moveSection', 'setSlideSize', 'materializeMasters']);

function record(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function hex(value: unknown): boolean {
  return typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value);
}

/** A solid or gradient fill as backgrounds take them, with RGB or scheme colors. */
function validFill(value: unknown): boolean {
  if (!record(value, ['type', 'color', 'gradient'])) return false;
  const color = (entry: unknown) => record(entry, ['rgb', 'themeColor']) &&
    (entry.rgb === undefined ? typeof entry.themeColor === 'string' : hex(entry.rgb));
  if (value.type === 'solid') return color(value.color) && value.gradient === undefined;
  if (value.type !== 'gradient' || !record(value.gradient, ['type', 'stops', 'angle'])) return false;
  const { type, stops, angle } = value.gradient;
  if (type !== 'linear' && type !== 'circle' && type !== 'rect' && type !== 'shape') return false;
  return Array.isArray(stops) && stops.length >= 2 && stops.length <= 16 &&
    stops.every((stop) => record(stop, ['position', 'color']) && typeof stop.position === 'number' &&
      stop.position >= 0 && stop.position <= 100_000 && color(stop.color)) &&
    (angle === undefined || typeof angle === 'number' && angle >= 0 && angle < 360);
}

function validBackground(value: unknown): value is SlideBackground {
  if (!record(value, ['kind', 'fill', 'picture'])) return false;
  switch (value.kind) {
    case 'inherit': return value.fill === undefined && value.picture === undefined;
    case 'fill': return validFill(value.fill) && value.picture === undefined;
    case 'picture': {
      const picture = value.picture;
      return value.fill === undefined && record(picture, ['contentType', 'mediaBase64']) &&
        typeof picture.contentType === 'string' && PICTURE_TYPES.includes(picture.contentType) &&
        typeof picture.mediaBase64 === 'string' && picture.mediaBase64.length > 0 &&
        picture.mediaBase64.length <= MAX_PICTURE_BASE64 && /^[A-Za-z0-9+/]+={0,2}$/.test(picture.mediaBase64);
    }
    default: return false;
  }
}

function validSize(value: unknown): value is SlideSize {
  return record(value, ['widthEmu', 'heightEmu', 'sizeType']) &&
    [value.widthEmu, value.heightEmu].every((extent) => Number.isSafeInteger(extent) &&
      (extent as number) >= MIN_EXTENT && (extent as number) <= MAX_EXTENT) &&
    (value.sizeType === undefined || typeof value.sizeType === 'string' && SIZE_TYPES.includes(value.sizeType));
}

function sectionName(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0 && [...value].length <= MAX_SECTION_NAME &&
    !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff￾￿]/u.test(value);
}

/**
 * The invocation of a slide design method: hidden slides, backgrounds, layouts, sections, the slide
 * size and the masters; `null` for a refused one, `undefined` for other methods.
 */
export function prepareDesign(handle: PresentationHandle, snapshot: DeckSnapshot,
  mutation: PresentationCommandMutation): (() => unknown) | null | undefined {
  const { method } = mutation;
  if (!DESIGN_METHODS.has(method)) return undefined;
  const args = mutation.args as unknown[];
  const live = new Set(snapshot.slides.map((slide) => slide.id));
  const slideIds = (value: unknown): value is string[] => Array.isArray(value) && value.length > 0 &&
    new Set(value).size === value.length && value.every((id) => typeof id === 'string' && live.has(id));
  const hidesEvery = (ids: readonly string[]) => snapshot.slides.every((slide) => slide.hidden || ids.includes(slide.id));
  const sections = snapshot.sections ?? [];
  const section = (value: unknown) => typeof value === 'string' && sections.some((entry) => entry.id === value);
  const masterView = handle.masterView();
  if (masterView && !['materializeMasters', 'setSlideBackground', 'setSlidesBackground'].includes(method)) return null;
  switch (method) {
    case 'setSlideHidden':
      return args.length === 2 && live.has(args[0] as string) && typeof args[1] === 'boolean' &&
        !(args[1] && hidesEvery([args[0] as string])) ? () => handle.setSlideHidden(args[0] as string, args[1] as boolean)
        : null;
    case 'setSlidesHidden':
      return args.length === 2 && slideIds(args[0]) && typeof args[1] === 'boolean' &&
        !(args[1] && hidesEvery(args[0] as string[])) ? () => handle.setSlidesHidden(args[0] as string[], args[1] as boolean)
        : null;
    case 'setSlideBackground':
      return args.length === 2 && live.has(args[0] as string) && validBackground(args[1])
        ? () => handle.setSlideBackground(args[0] as string, args[1] as SlideBackground) : null;
    case 'setSlidesBackground':
      return args.length === 2 && slideIds(args[0]) && validBackground(args[1])
        ? () => handle.setSlidesBackground(args[0] as string[], args[1] as SlideBackground) : null;
    case 'setSlidesLayout': {
      if (args.length !== 2 || !slideIds(args[0]) || typeof args[1] !== 'string') return null;
      const layouts = presentationMetadata(handle).layouts ?? [];
      const target = layouts.find((layout) => layout.partPath === args[1]);
      if (!target) return null;
      const master = (path: string | null) => layouts.find((layout) => layout.partPath === path)?.masterPartPath ?? null;
      const ids = args[0] as string[];
      return ids.every((id) => master(snapshot.slides.find((slide) => slide.id === id)!.layoutPartPath) === target.masterPartPath)
        ? () => handle.setSlidesLayout(ids, args[1] as string) : null;
    }
    case 'addSection':
      return (args.length === 2 || args.length === 3 && sectionName(args[2])) && live.has(args[0] as string) &&
        sectionName(args[1]) ? () => handle.addSection(args[0] as string, args[1] as string, args[2] as string | undefined)
        : null;
    case 'renameSection':
      return args.length === 2 && section(args[0]) && sectionName(args[1])
        ? () => handle.renameSection(args[0] as string, args[1] as string) : null;
    case 'removeSection':
      return args.length === 1 && section(args[0]) ? () => handle.removeSection(args[0] as string) : null;
    case 'moveSection':
      return args.length === 2 && section(args[0]) && Number.isSafeInteger(args[1]) && (args[1] as number) >= 0 &&
        (args[1] as number) < sections.length ? () => handle.moveSection(args[0] as string, args[1] as number) : null;
    case 'setSlideSize':
      return args.length >= 1 && args.length <= 2 && validSize(args[0]) &&
        (args[1] === undefined || args[1] === 'scale' || args[1] === 'keep')
        ? () => handle.setSlideSize(args[0] as SlideSize, args[1] as SlideSizeMode | undefined) : null;
    case 'materializeMasters':
      return args.length === 0 ? () => handle.materializeMasters() : null;
    default: return null;
  }
}
