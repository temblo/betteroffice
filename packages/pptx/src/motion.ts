import type { AnimationClass, AnimationDraft, AnimationPatch, AnimationSnapshot, ShapeSnapshot, SlideTransitionPatch } from './types';

/**
 * Transition kinds the slideshow plays, and the directions each takes, its default first.
 * @experimental
 */
export const TRANSITION_DIRECTIONS: Readonly<Record<string, readonly string[]>> = Object.freeze({
  none: [], cut: [], fade: [], push: ['left', 'right', 'up', 'down'], wipe: ['left', 'right', 'up', 'down'],
  split: ['horizontalOut', 'horizontalIn', 'verticalOut', 'verticalIn'], reveal: ['left', 'right'],
  cover: ['left', 'right', 'up', 'down', 'leftUp', 'rightUp', 'leftDown', 'rightDown'],
  uncover: ['left', 'right', 'up', 'down', 'leftUp', 'rightUp', 'leftDown', 'rightDown'], zoom: ['in', 'out'],
});

/**
 * The transition kinds that can pass through black.
 * @experimental
 */
export const TRANSITION_BLACK = Object.freeze(['cut', 'fade', 'reveal']);

/**
 * The effects each class plays.
 * @experimental
 */
export const ANIMATION_EFFECTS: Readonly<Record<'entrance' | 'exit' | 'emphasis', readonly string[]>> = Object.freeze({
  entrance: ['appear', 'fade', 'fly', 'float', 'wipe', 'zoom', 'growTurn'],
  exit: ['appear', 'fade', 'fly', 'float', 'wipe', 'zoom', 'growTurn'],
  emphasis: ['pulse', 'spin', 'growShrink', 'transparency'],
});

/**
 * The directions each effect takes, its default first.
 * @experimental
 */
export const ANIMATION_DIRECTIONS: Readonly<Record<string, readonly string[]>> = Object.freeze({
  fly: ['bottom', 'left', 'right', 'top'], wipe: ['bottom', 'left', 'right', 'top'], float: ['up', 'down'],
  zoom: ['object', 'slide'], spin: ['clockwise', 'counterClockwise'], growShrink: ['both', 'horizontal', 'vertical'],
});

/**
 * The lowest, highest and default amount of the effects that take one.
 * @experimental
 */
export const ANIMATION_AMOUNTS: Readonly<Record<string, readonly [number, number, number]>> = Object.freeze({
  spin: [1, 3600, 360], growShrink: [10, 1000, 150], transparency: [0, 100, 50],
});

const MAX_TRANSITION_MS = 60_000;
const MAX_ADVANCE_MS = 86_400_000;
const MAX_EFFECT_MS = 600_000;
const MAX_DELAY_MS = 3_600_000;

/** `table`'s own entry at `key`, never one its prototype holds. */
function entry<T>(table: Readonly<Record<string, T>>, key: unknown): T | undefined {
  return typeof key === 'string' && Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined;
}

function record(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function within(value: unknown, low: number, high: number): boolean {
  return Number.isSafeInteger(value) && (value as number) >= low && (value as number) <= high;
}

const TRIGGERS = ['onClick', 'withPrevious', 'afterPrevious'];

/** @internal Whether `patch` is a transition change the engine takes for a slide whose kind is `current`. */
export function validTransitionPatch(value: unknown, current: string): value is SlideTransitionPatch {
  if (!record(value, ['kind', 'direction', 'throughBlack', 'durationMs', 'advanceOnClick', 'advanceAfterMs'])) return false;
  if (Object.keys(value).length === 0) return false;
  if (value.kind !== undefined && !entry(TRANSITION_DIRECTIONS, value.kind)) return false;
  const kind = (value.kind as string | undefined) ?? current;
  const directions = entry(TRANSITION_DIRECTIONS, kind);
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
  if (direction !== undefined && !(typeof direction === 'string' && (entry(ANIMATION_DIRECTIONS, effect) ?? []).includes(direction))) {
    return false;
  }
  const range = entry(ANIMATION_AMOUNTS, effect);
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

/** @internal Whether `draft` adds an effect the engine takes on the slide. */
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

/** @internal Whether `patch` changes `effect` as the engine takes it. */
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
  const direction = value.direction ?? ((effect.direction && (entry(ANIMATION_DIRECTIONS, name) ?? []).includes(effect.direction))
    ? effect.direction : undefined);
  const amount = value.amount ?? (effect.effect === name ? effect.amount : undefined);
  if (!checkedEffect(className, name, direction, amount)) return false;
  const byParagraph = value.byParagraph ?? effect.byParagraph ?? false;
  if (typeof byParagraph !== 'boolean') return false;
  const shape = effect.shapeId ? findShape(shapes, effect.shapeId)?.shape : undefined;
  return !byParagraph || Boolean(shape && holdsText(shape));
}

