import type { PresentationHandle } from '../wasm/loader';
import type { AnimationDraft, AnimationPatch, DeckSnapshot, SlideTransitionPatch } from '../types';
import { validAnimationDraft, validAnimationPatch, validTransitionPatch } from '../motion';
import type { PresentationCommandMutation } from './commandProtocol';

const MOTION_METHODS = new Set(['setSlideTransition', 'setSlidesTransition', 'addAnimation', 'setAnimation',
  'removeAnimation', 'moveAnimation']);

function within(value: unknown, low: number, high: number): boolean {
  return Number.isSafeInteger(value) && (value as number) >= low && (value as number) <= high;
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
