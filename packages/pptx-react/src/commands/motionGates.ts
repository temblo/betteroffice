import {
  ANIMATION_AMOUNTS, ANIMATION_DIRECTIONS, ANIMATION_EFFECTS, TRANSITION_DIRECTIONS, validTransitionPatch,
} from '@betteroffice/pptx';
import type { AnimationSnapshot, SlideTransition } from '@betteroffice/pptx';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { documentGate, reviewGate, writeGate, type PptxCommandChoice, type PptxCommandEnvironment,
  type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandArgs, PptxCommandId } from './types';

/** The slides, effects and selection the transition and animation commands read. */
export interface PptxMotionEnvironment {
  /** The slides the transition command acts on: the host's selection, or the current slide. */
  slides: readonly PptxMotionSlide[];
  /** Every slide in deck order. */
  all: readonly PptxMotionSlide[];
  /** The current slide's effects in play order; `null` until they are read. */
  active: { slideId: string; animations: readonly AnimationSnapshot[] } | null;
  /** The shapes selected at the top of the current slide, the leading one first. */
  shapeIds: readonly string[];
  /** The effect the host selected with `selectAnimation`. */
  selectedAnimationId: string | null;
  /** The masters and layouts are shown in place of the slides. */
  masterView: boolean;
}

export interface PptxMotionSlide {
  id: string;
  transition: SlideTransition | null;
}

const MOTION_COMMANDS = new Set<PptxCommandId>(['slideTransition', 'addAnimation', 'animation', 'removeAnimation',
  'moveAnimation']);
const NONE: SlideTransition = Object.freeze({ kind: 'none', durationMs: 0, advanceOnClick: true });
const CLASSES = ['entrance', 'exit', 'emphasis'] as const;
const PATCH_KEYS = ['class', 'effect', 'direction', 'amount', 'trigger', 'delayMs', 'durationMs', 'byParagraph'];
const TRIGGERS = ['onClick', 'withPrevious', 'afterPrevious'];
const MAX_EFFECT_MS = 600_000;
const MAX_DELAY_MS = 3_600_000;

/** The label key of a transition kind. */
export function transitionLabelKey(kind: string): TranslationKey {
  return (Object.hasOwn(TRANSITION_DIRECTIONS, kind) ? `commands.transitions.${kind}` : 'commands.transitions.other') as TranslationKey;
}

/** The label key of an effect of a class. */
export function animationLabelKey(className: string, effect: string | undefined): TranslationKey {
  if (!effect) return 'commands.otherEffect';
  const table = className === 'exit' ? 'exits' : className === 'emphasis' ? 'emphases' : 'entrances';
  return `commands.${table}.${effect}` as TranslationKey;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function within(value: unknown, low: number, high: number): boolean {
  return Number.isSafeInteger(value) && (value as number) >= low && (value as number) <= high;
}

function ids(value: unknown): boolean {
  return value === undefined || Array.isArray(value) && value.length > 0 && new Set(value).size === value.length &&
    value.every((id) => typeof id === 'string');
}

function directionsOf(effect: string): readonly string[] {
  return Object.hasOwn(ANIMATION_DIRECTIONS, effect) ? ANIMATION_DIRECTIONS[effect]! : [];
}

/** Whether `effect` of `className` takes `direction` and `amount`. */
function effectSettings(className: unknown, effect: unknown, direction: unknown, amount: unknown): boolean {
  if (className !== 'entrance' && className !== 'exit' && className !== 'emphasis') return false;
  if (typeof effect !== 'string' || !ANIMATION_EFFECTS[className].includes(effect)) return false;
  if (direction !== undefined && !(typeof direction === 'string' && directionsOf(effect).includes(direction))) return false;
  if (amount === undefined) return true;
  const range = Object.hasOwn(ANIMATION_AMOUNTS, effect) ? ANIMATION_AMOUNTS[effect] : undefined;
  return Boolean(range) && typeof amount === 'number' && Number.isFinite(amount) && amount >= range![0] && amount <= range![1];
}

function timing(value: Record<string, unknown>): boolean {
  return (value.trigger === undefined || TRIGGERS.includes(value.trigger as string)) &&
    (value.delayMs === undefined || within(value.delayMs, 0, MAX_DELAY_MS)) &&
    (value.durationMs === undefined || within(value.durationMs, 0, MAX_EFFECT_MS)) &&
    (value.byParagraph === undefined || typeof value.byParagraph === 'boolean');
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  switch (id) {
    case 'slideTransition': return isRecord(args) && isRecord(args.transition) && ids(args.slideIds) &&
      (args.all === undefined || typeof args.all === 'boolean');
    case 'addAnimation': return isRecord(args) && effectSettings(args.class, args.effect, args.direction, args.amount) &&
      timing(args) && (args.shapeId === undefined || typeof args.shapeId === 'string');
    case 'animation': return isRecord(args) && Object.keys(args).every((key) => key === 'animationId' || PATCH_KEYS.includes(key)) &&
      (args.animationId === undefined || typeof args.animationId === 'string') && timing(args) &&
      (args.class === undefined || CLASSES.includes(args.class as never));
    case 'removeAnimation': return args === null || isRecord(args) &&
      (args.animationId === undefined || typeof args.animationId === 'string');
    case 'moveAnimation': return isRecord(args) && (args.animationId === undefined || typeof args.animationId === 'string') &&
      (args.index !== undefined) !== (args.by !== undefined) &&
      (args.index === undefined || within(args.index, 0, Number.MAX_SAFE_INTEGER)) &&
      (args.by === undefined || args.by === -1 || args.by === 1);
    default: return false;
  }
}

/** The slides a command names, the environment's selection, or every slide; `null` when one is not a slide. */
export function motionTargets(motion: PptxMotionEnvironment, slideIds: readonly string[] | undefined,
  all = false): PptxMotionSlide[] | null {
  if (all) return [...motion.all];
  if (!slideIds) return [...motion.slides];
  const found = slideIds.map((id) => motion.all.find((slide) => slide.id === id));
  return found.every(Boolean) ? found as PptxMotionSlide[] : null;
}

/**
 * The effect a command acts on: the one it names, the selected one, or the first of the selected
 * shape's; `null` when there is none on the current slide.
 */
export function motionEffect(motion: PptxMotionEnvironment, animationId: string | undefined): AnimationSnapshot | null {
  const effects = motion.active?.animations ?? [];
  if (animationId !== undefined) return effects.find((effect) => effect.id === animationId) ?? null;
  const selected = effects.find((effect) => effect.id === motion.selectedAnimationId);
  if (selected) return selected;
  const shape = motion.shapeIds[0];
  return shape ? effects.find((effect) => effect.shapeId === shape) ?? null : null;
}

function sameTransition(values: readonly SlideTransition[]): SlideTransition | null {
  const [first] = values;
  return first && values.every((value) => JSON.stringify(value) === JSON.stringify(first)) ? first : null;
}

/** The effect a patch makes of `effect`, or `null` when the engine would refuse it. */
function patchedEffect(effect: AnimationSnapshot, patch: Record<string, unknown>): boolean {
  const reshapes = ['class', 'effect', 'direction', 'amount', 'durationMs', 'byParagraph'].some((key) => patch[key] !== undefined);
  if (!reshapes) return true;
  const className = (patch.class ?? effect.class) as string;
  if (className !== 'entrance' && className !== 'exit' && className !== 'emphasis') return false;
  const kept = effect.effect && ANIMATION_EFFECTS[className].includes(effect.effect) ? effect.effect : undefined;
  const name = (patch.effect as string | undefined) ?? kept ?? (patch.class !== undefined ? ANIMATION_EFFECTS[className][0] : undefined);
  if (!name) return false;
  const direction = patch.direction ?? (effect.direction && directionsOf(name).includes(effect.direction)
    ? effect.direction : undefined);
  const amount = patch.amount ?? (effect.effect === name ? effect.amount : undefined);
  return effectSettings(className, name, direction, amount);
}

/**
 * @internal Gates, values and options of the transition and animation commands; other ids are
 * left to the built-in gate.
 */
export function pptxMotionGates(id: PptxCommandId, args: unknown,
  env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  const motion = env.motion;
  if (!MOTION_COMMANDS.has(id) || !motion) return undefined;
  if (motion.masterView) return { gate: documentGate(env) ?? 'master-view' };
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  const write = writeGate(env) ?? reviewGate(env);
  const t = env.translate;
  const result = <K extends PptxCommandId>(evaluation: PptxCommandEvaluation<K>) =>
    evaluation as unknown as PptxCommandEvaluation;
  switch (id) {
    case 'slideTransition': {
      const transitionArgs = args as PptxCommandArgs['slideTransition'] | undefined;
      const targets = motionTargets(motion, transitionArgs?.slideIds, transitionArgs?.all);
      const value = targets?.length ? sameTransition(targets.map((slide) => slide.transition ?? NONE)) : null;
      const options: PptxCommandChoice<'slideTransition'>[] = Object.keys(TRANSITION_DIRECTIONS).map((kind) => ({
        args: { transition: { kind: kind as never } }, label: t(transitionLabelKey(kind)) }));
      const wanted = transitionArgs?.transition;
      const valid = !wanted || (targets ?? []).every((slide) =>
        validTransitionPatch(wanted, slide.transition?.kind ?? 'none'));
      return result<'slideTransition'>({ gate: write ?? (targets?.length ? null : 'slide-required') ??
        (valid ? null : 'invalid-arguments'), value, options,
        active: wanted?.kind && value ? value.kind === wanted.kind &&
          (wanted.direction === undefined || value.direction === wanted.direction) : undefined });
    }
    case 'addAnimation': {
      const addArgs = args as PptxCommandArgs['addAnimation'] | undefined;
      const shapes = addArgs?.shapeId ? [addArgs.shapeId] : motion.shapeIds;
      const options: PptxCommandChoice<'addAnimation'>[] = CLASSES.flatMap((className) =>
        ANIMATION_EFFECTS[className].map((effect) => ({ args: { class: className, effect: effect as never },
          label: t(animationLabelKey(className, effect)) })));
      return result<'addAnimation'>({ gate: write ?? (motion.active ? null : 'document-loading') ??
        (shapes.length ? null : 'shape-required'), value: null, options });
    }
    case 'animation': {
      const patch = args as PptxCommandArgs['animation'] | undefined;
      const effect = motionEffect(motion, patch?.animationId);
      const className = effect && CLASSES.includes(effect.class as never) ? effect.class as typeof CLASSES[number] : null;
      const options: PptxCommandChoice<'animation'>[] = className ? ANIMATION_EFFECTS[className].map((name) => ({
        args: { effect: name as never }, label: t(animationLabelKey(className, name)) })) : [];
      const gate = write ?? (effect ? null : 'animation-required') ??
        (patch && !patchedEffect(effect!, patch as Record<string, unknown>) ? 'invalid-arguments' : null);
      return result<'animation'>({ gate, value: effect, options,
        active: patch?.effect && effect ? effect.effect === patch.effect : undefined });
    }
    case 'removeAnimation': {
      const removeArgs = args as PptxCommandArgs['removeAnimation'] | undefined;
      const effect = motionEffect(motion, removeArgs?.animationId ?? undefined);
      const shapes = new Set(motion.shapeIds);
      const any = effect || (motion.active?.animations ?? []).some((entry) => entry.shapeId && shapes.has(entry.shapeId));
      return { gate: write ?? (any ? null : 'animation-required') };
    }
    case 'moveAnimation': {
      const moveArgs = args as PptxCommandArgs['moveAnimation'] | undefined;
      const effect = motionEffect(motion, moveArgs?.animationId);
      const effects = motion.active?.animations ?? [];
      const index = effect ? effects.indexOf(effect) : -1;
      const target = moveArgs?.index ?? (moveArgs?.by !== undefined ? index + moveArgs.by : undefined);
      const gate = write ?? (effect ? null : 'animation-required') ??
        (target !== undefined && (target < 0 || target >= effects.length) ? 'invalid-arguments' : null);
      return result<'moveAnimation'>({ gate, value: index < 0 ? null : index });
    }
    default: return undefined;
  }
}
