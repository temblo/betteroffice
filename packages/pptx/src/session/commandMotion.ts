import type { PresentationHandle } from '../wasm/loader';
import type {
  AnimationClass, AnimationDraft, AnimationPatch, AnimationSnapshot, DeckSnapshot, ShapeSnapshot, SlideTransitionPatch,
} from '../types';
import type { PresentationCommandMutation } from './commandProtocol';

const MOTION_METHODS = new Set(['setSlideTransition', 'setSlidesTransition', 'addAnimation', 'setAnimation',
  'removeAnimation', 'moveAnimation']);

/** Transition kinds the slideshow plays, and the directions each takes, its default first. */
export const TRANSITION_DIRECTIONS: Readonly<Record<string, readonly string[]>> = Object.freeze({
  none: [], cut: [], fade: [], push: ['left', 'right', 'up', 'down'], wipe: ['left', 'right', 'up', 'down'],
  split: ['horizontalOut', 'horizontalIn', 'verticalOut', 'verticalIn'], reveal: ['left', 'right'],
  cover: ['left', 'right', 'up', 'down', 'leftUp', 'rightUp', 'leftDown', 'rightDown'],
  uncover: ['left', 'right', 'up', 'down', 'leftUp', 'rightUp', 'leftDown', 'rightDown'], zoom: ['in', 'out'],
});

/** The kinds that can pass through black. */
export const TRANSITION_BLACK = Object.freeze(['cut', 'fade', 'reveal']);

/** The effects each class plays. */
export const ANIMATION_EFFECTS: Readonly<Record<'entrance' | 'exit' | 'emphasis', readonly string[]>> = Object.freeze({
  entrance: ['appear', 'fade', 'fly', 'float', 'wipe', 'zoom', 'growTurn'],
  exit: ['appear', 'fade', 'fly', 'float', 'wipe', 'zoom', 'growTurn'],
  emphasis: ['pulse', 'spin', 'growShrink', 'transparency'],
});

/** The directions each effect takes, its default first. */
export const ANIMATION_DIRECTIONS: Readonly<Record<string, readonly string[]>> = Object.freeze({
  fly: ['bottom', 'left', 'right', 'top'], wipe: ['bottom', 'left', 'right', 'top'], float: ['up', 'down'],
  zoom: ['object', 'slide'], spin: ['clockwise', 'counterClockwise'], growShrink: ['both', 'horizontal', 'vertical'],
});

/** The range of the amount an effect takes. */
export const ANIMATION_AMOUNTS: Readonly<Record<string, readonly [number, number, number]>> = Object.freeze({
  spin: [1, 3600, 360], growShrink: [10, 1000, 150], transparency: [0, 100, 50],
});

const MAX_TRANSITION_MS = 60_000;
const MAX_ADVANCE_MS = 86_400_000;
const MAX_EFFECT_MS = 600_000;
const MAX_DELAY_MS = 3_600_000;

function record(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function within(value: unknown, low: number, high: number): boolean {
  return Number.isSafeInteger(value) && (value as number) >= low && (value as number) <= high;
}

const TRIGGERS = ['onClick', 'withPrevious', 'afterPrevious'];

/** Whether `patch` is a transition change the engine takes for a slide whose kind is `current`. */
export function validTransitionPatch(value: unknown, current: string): value is SlideTransitionPatch {
  if (!record(value, ['kind', 'direction', 'throughBlack', 'durationMs', 'advanceOnClick', 'advanceAfterMs'])) return false;
  if (Object.keys(value).length === 0) return false;
  if (value.kind !== undefined && !(typeof value.kind === 'string' && value.kind in TRANSITION_DIRECTIONS)) return false;
  const kind = (value.kind as string | undefined) ?? current;
  const directions = TRANSITION_DIRECTIONS[kind];
  if (value.direction !== undefined && !(typeof value.direction === 'string' && directions?.includes(value.direction))) return false;
  if (value.throughBlack !== undefined && (typeof value.throughBlack !== 'boolean' ||
    value.throughBlack && !TRANSITION_BLACK.includes(kind))) return false;
  if (value.durationMs !== undefined && !within(value.durationMs, kind === 'none' ? 0 : 1, MAX_TRANSITION_MS)) return false;
  if (value.advanceOnClick !== undefined && typeof value.advanceOnClick !== 'boolean') return false;
  return value.advanceAfterMs === undefined || value.advanceAfterMs === null || within(value.advanceAfterMs, 0, MAX_ADVANCE_MS);
}

function holdsText(shape: ShapeSnapshot): boolean {
  return shape.kind === 'shape' && (shape.textStories ?? []).some((story) =>
    story.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.text.length > 0)));
}

function checkedEffect(className: unknown, effect: unknown, direction: unknown, amount: unknown): boolean {
  if (className !== 'entrance' && className !== 'exit' && className !== 'emphasis') return false;
  if (typeof effect !== 'string' || !ANIMATION_EFFECTS[className].includes(effect)) return false;
  if (direction !== undefined && !(typeof direction === 'string' && (ANIMATION_DIRECTIONS[effect] ?? []).includes(direction))) return false;
  const range = ANIMATION_AMOUNTS[effect];
  if (amount === undefined) return true;
  return Boolean(range) && typeof amount === 'number' && Number.isFinite(amount) && amount >= range![0] && amount <= range![1];
}

function checkedTiming(value: Record<string, unknown>): boolean {
  return (value.trigger === undefined || TRIGGERS.includes(value.trigger as string)) &&
    (value.delayMs === undefined || within(value.delayMs, 0, MAX_DELAY_MS)) &&
    (value.durationMs === undefined || within(value.durationMs, 0, MAX_EFFECT_MS));
}

function findShape(shapes: readonly ShapeSnapshot[], id: string, top = true): { shape: ShapeSnapshot; top: boolean } | null {
  for (const shape of shapes) {
    if (shape.id === id) return { shape, top };
    const found = findShape(shape.children ?? [], id, false);
    if (found) return found;
  }
  return null;
}

/** Whether `draft` adds an effect the engine takes on the slide. */
export function validAnimationDraft(value: unknown, shapes: readonly ShapeSnapshot[], count: number): value is AnimationDraft {
  if (!record(value, ['shapeId', 'class', 'effect', 'direction', 'amount', 'trigger', 'delayMs', 'durationMs',
    'byParagraph', 'index'])) return false;
  if (typeof value.shapeId !== 'string') return false;
  const found = findShape(shapes, value.shapeId);
  if (!found?.top || !checkedEffect(value.class, value.effect, value.direction, value.amount) || !checkedTiming(value)) return false;
  if (value.byParagraph !== undefined && (typeof value.byParagraph !== 'boolean' || value.byParagraph && !holdsText(found.shape))) {
    return false;
  }
  return value.index === undefined || within(value.index, 0, count);
}

/** Whether `patch` changes `effect` as the engine takes it. */
export function validAnimationPatch(value: unknown, effect: AnimationSnapshot, shapes: readonly ShapeSnapshot[]): value is AnimationPatch {
  if (!record(value, ['class', 'effect', 'direction', 'amount', 'trigger', 'delayMs', 'durationMs', 'byParagraph'])) return false;
  if (Object.keys(value).length === 0 || !checkedTiming(value)) return false;
  const reshapes = ['class', 'effect', 'direction', 'amount', 'durationMs', 'byParagraph'].some((key) => value[key] !== undefined);
  if (!reshapes) return true;
  const className = (value.class ?? effect.class) as AnimationClass;
  if (className !== 'entrance' && className !== 'exit' && className !== 'emphasis') return false;
  const kept = effect.effect && ANIMATION_EFFECTS[className].includes(effect.effect) ? effect.effect : undefined;
  const name = value.effect ?? kept ?? (value.class !== undefined ? ANIMATION_EFFECTS[className][0] : undefined);
  if (name === undefined) return false;
  const direction = value.direction ?? ((effect.direction && (ANIMATION_DIRECTIONS[name as string] ?? []).includes(effect.direction))
    ? effect.direction : undefined);
  const amount = value.amount ?? (effect.effect === name ? effect.amount : undefined);
  if (!checkedEffect(className, name, direction, amount)) return false;
  const byParagraph = value.byParagraph ?? effect.byParagraph ?? false;
  if (typeof byParagraph !== 'boolean') return false;
  const shape = effect.shapeId ? findShape(shapes, effect.shapeId)?.shape : undefined;
  return !byParagraph || Boolean(shape && holdsText(shape));
}

/**
 * The invocation of a transition or animation method; `null` for a refused one, `undefined` for
 * other methods.
 */
export function prepareMotion(handle: PresentationHandle, snapshot: DeckSnapshot,
  mutation: PresentationCommandMutation): (() => unknown) | null | undefined {
  const { method } = mutation;
  if (!MOTION_METHODS.has(method)) return undefined;
  if (typeof handle.masterView === 'function' && handle.masterView()) return null;
  const args = mutation.args as unknown[];
  const slideOf = (id: unknown) => typeof id === 'string' ? snapshot.slides.find((slide) => slide.id === id) : undefined;
  const effectOf = (slideId: unknown, effectId: unknown) => {
    const slide = slideOf(slideId);
    const index = slide?.animations?.findIndex((effect) => effect.id === effectId) ?? -1;
    return slide && index >= 0 ? { slide, index, effect: slide.animations![index]! } : null;
  };
  switch (method) {
    case 'setSlideTransition': {
      const slide = slideOf(args[0]);
      return args.length === 2 && slide && validTransitionPatch(args[1], slide.transition?.kind ?? 'none')
        ? () => handle.setSlideTransition(slide.id, args[1] as SlideTransitionPatch) : null;
    }
    case 'setSlidesTransition': {
      const ids = args[0];
      if (args.length !== 2 || !Array.isArray(ids) || ids.length === 0 || new Set(ids).size !== ids.length) return null;
      const slides = ids.map(slideOf);
      return slides.every((slide) => slide && validTransitionPatch(args[1], slide.transition?.kind ?? 'none'))
        ? () => handle.setSlidesTransition(ids as string[], args[1] as SlideTransitionPatch) : null;
    }
    case 'addAnimation': {
      const slide = slideOf(args[0]);
      return args.length === 2 && slide && validAnimationDraft(args[1], slide.shapes, slide.animations?.length ?? 0)
        ? () => handle.addAnimation(slide.id, args[1] as AnimationDraft) : null;
    }
    case 'setAnimation': {
      const found = effectOf(args[0], args[1]);
      return args.length === 3 && found && validAnimationPatch(args[2], found.effect, found.slide.shapes)
        ? () => handle.setAnimation(found.slide.id, found.effect.id, args[2] as AnimationPatch) : null;
    }
    case 'removeAnimation': {
      const found = effectOf(args[0], args[1]);
      return args.length === 2 && found ? () => handle.removeAnimation(found.slide.id, found.effect.id) : null;
    }
    case 'moveAnimation': {
      const found = effectOf(args[0], args[1]);
      return args.length === 3 && found && within(args[2], 0, found.slide.animations!.length - 1)
        ? () => handle.moveAnimation(found.slide.id, found.effect.id, args[2] as number) : null;
    }
    default: return null;
  }
}
