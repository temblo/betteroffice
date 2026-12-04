import { expect, test } from 'bun:test';
import { validAnimationDraft, validAnimationPatch, validTransitionPatch } from './motion';
import type { AnimationSnapshot, ShapeSnapshot } from './types';

const PROTOTYPE_KEYS = ['constructor', 'toString', 'hasOwnProperty', '__proto__', 'valueOf'];

test('a prototype key is no transition kind, effect or direction', () => {
  for (const key of PROTOTYPE_KEYS) {
    expect(validTransitionPatch({ kind: key }, 'none'), key).toBe(false);
    expect(validTransitionPatch({ kind: key, direction: 'left' }, 'none'), key).toBe(false);
    expect(validTransitionPatch({ direction: key }, 'push'), key).toBe(false);
    expect(validTransitionPatch({ direction: 'left' }, key), `a ${key} transition from a file`).toBe(false);
  }
  const shapes = [{ id: 'box', kind: 'shape', children: [], textStories: [] }] as unknown as ShapeSnapshot[];
  const effect: AnimationSnapshot = { id: 'a', shapeId: 'box', class: 'entrance', effect: 'fade', trigger: 'onClick',
    delayMs: 0, durationMs: 500 };
  for (const key of PROTOTYPE_KEYS) {
    expect(validAnimationDraft({ shapeId: 'box', class: 'entrance', effect: key }, shapes, 0), key).toBe(false);
    expect(validAnimationDraft({ shapeId: 'box', class: 'entrance', effect: 'fly', direction: key }, shapes, 0), key).toBe(false);
    expect(validAnimationDraft({ shapeId: 'box', class: 'emphasis', effect: 'pulse', amount: 1 }, shapes, 0)).toBe(false);
    expect(validAnimationPatch({ effect: key }, effect, shapes), key).toBe(false);
    expect(validAnimationPatch({ direction: key }, { ...effect, effect: 'fly' }, shapes), key).toBe(false);
    expect(validAnimationPatch({ durationMs: 900 }, { ...effect, effect: key as never }, shapes), `a ${key} effect from a file`).toBe(false);
  }
  expect(validTransitionPatch({ kind: 'push', direction: 'up' }, 'none')).toBe(true);
  expect(validAnimationPatch({ effect: 'fly', direction: 'left' }, effect, shapes)).toBe(true);
});
