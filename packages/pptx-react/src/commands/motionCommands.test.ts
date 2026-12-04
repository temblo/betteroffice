import { describe, expect, test } from 'bun:test';
import type { AnimationSnapshot } from '@betteroffice/pptx';
import { evaluatePptxCommand } from './evaluate';
import { motionEffect, transitionLabelKey, type PptxMotionEnvironment } from './motionGates';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';

function effect(id: string, shapeId: string, overrides: Partial<AnimationSnapshot> = {}): AnimationSnapshot {
  return { id, shapeId, class: 'entrance', effect: 'fade', trigger: 'onClick', delayMs: 0, durationMs: 500, ...overrides };
}

function motion(overrides: Partial<PptxMotionEnvironment> = {}): PptxMotionEnvironment {
  const all = [
    { id: 'a', transition: { kind: 'push', direction: 'up' as const, durationMs: 1000, advanceOnClick: true } },
    { id: 'b', transition: null },
    { id: 'c', transition: { kind: 'push', direction: 'up' as const, durationMs: 1000, advanceOnClick: true } },
  ];
  return { slides: [all[0]!], all,
    active: { slideId: 'a', animations: [effect('e1', 'title'), effect('e2', 'body', { class: 'emphasis', effect: 'spin',
      direction: 'clockwise', amount: 360 }), effect('e3', 'title', { class: 'path', effect: undefined })] },
    shapeIds: ['body'], selectedAnimationId: null, masterView: false, ...overrides };
}

function state<K extends PptxCommandId>(id: K, args?: PptxCommandArgs[K], overrides: Partial<PptxMotionEnvironment> = {},
  readOnly = false) {
  return evaluatePptxCommand(id, args, testEnvironment({ motion: motion(overrides), readOnly }));
}

describe('transition and animation commands', () => {
  test('a prototype key is no transition kind or effect', () => {
    for (const key of ['constructor', 'toString', '__proto__']) {
      expect(transitionLabelKey(key), key).toBe('commands.transitions.other');
      expect(state('slideTransition', { transition: { kind: key } } as never).disabledReason?.code, key)
        .toBe('invalid-arguments');
      expect(state('animation', { effect: key } as never, { selectedAnimationId: 'e1' }).disabledReason?.code, key)
        .toBe('invalid-arguments');
      expect(state('animation', { durationMs: 900 }, { selectedAnimationId: 'e1', active: { slideId: 'a',
        animations: [effect('e1', 'title', { effect: key as never })] } }).disabledReason?.code, `a ${key} effect from a file`)
        .toBe('invalid-arguments');
    }
    expect(transitionLabelKey('push')).toBe('commands.transitions.push');
  });


  test('are document edits a read-only editor refuses and the master view puts off', () => {
    for (const [id, args] of [['slideTransition', { transition: { kind: 'fade' } }],
      ['addAnimation', { class: 'entrance', effect: 'fly' }], ['animation', { delayMs: 100 }], ['removeAnimation', null],
      ['moveAnimation', { by: 1 }]] as const) {
      expect(state(id, args as never).enabled, id).toBe(true);
      expect(state(id, args as never, {}, true).disabledReason?.code).toBe('read-only');
      expect(state(id, args as never, { masterView: true }).disabledReason?.code).toBe('master-view');
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument).toBe(true);
    }
  });

  test('a transition reports the targets one, none, or mixed, and lists the kinds', () => {
    expect(state('slideTransition').value).toMatchObject({ kind: 'push', direction: 'up' });
    expect(state('slideTransition', undefined, { slides: [motion().all[1]!] }).value).toMatchObject({ kind: 'none' });
    expect(state('slideTransition', { transition: { kind: 'push' }, all: true }).value).toBeNull();
    expect(state('slideTransition', { transition: { kind: 'push' }, slideIds: ['a', 'c'] }).active).toBe(true);
    const options = state('slideTransition').options!;
    expect(options.map((option) => option.label)).toEqual(['None', 'Cut', 'Fade', 'Push', 'Wipe', 'Split', 'Reveal', 'Cover',
      'Uncover', 'Zoom']);
    expect(options.find((option) => option.label === 'Push')?.state.active).toBe(true);
    expect(state('slideTransition', { transition: { kind: 'fade', direction: 'up' } }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('slideTransition', { transition: { kind: 'wipe' }, slideIds: ['z'] }).disabledReason?.code)
      .toBe('slide-required');
  });

  test('adding an effect needs a selected shape and settings the engine takes', () => {
    expect(state('addAnimation', { class: 'entrance', effect: 'fly', direction: 'left' }).enabled).toBe(true);
    expect(state('addAnimation', { class: 'entrance', effect: 'fly' }, { shapeIds: [] }).disabledReason?.code)
      .toBe('shape-required');
    expect(state('addAnimation', { class: 'entrance', effect: 'fly', shapeId: 'title' }, { shapeIds: [] }).enabled).toBe(true);
    expect(state('addAnimation', { class: 'emphasis', effect: 'fly' } as never).disabledReason?.code).toBe('invalid-arguments');
    expect(state('addAnimation', { class: 'entrance', effect: 'fly', direction: 'up' } as never).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('addAnimation', { class: 'emphasis', effect: 'spin', amount: 9000 }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('addAnimation', { class: 'entrance', effect: 'fade' }, { active: null }).disabledReason?.code)
      .toBe('document-loading');
    const options = state('addAnimation').options!;
    expect(options).toHaveLength(18);
    expect(options.slice(0, 3).map((option) => option.label)).toEqual(['Appear', 'Fade', 'Fly in']);
    expect(options.find((option) => option.args.class === 'exit' && option.args.effect === 'growTurn')?.label)
      .toBe('Shrink and turn');
  });

  test('the effect commands act on the named, selected or selected shape effect', () => {
    const environment = motion();
    expect(motionEffect(environment, undefined)?.id).toBe('e2');
    expect(motionEffect({ ...environment, selectedAnimationId: 'e3' }, undefined)?.id).toBe('e3');
    expect(motionEffect(environment, 'e1')?.id).toBe('e1');
    expect(motionEffect({ ...environment, shapeIds: [] }, undefined)).toBeNull();
    const current = state('animation');
    expect(current.value).toMatchObject({ id: 'e2', effect: 'spin', amount: 360 });
    expect(current.options?.map((option) => option.label)).toEqual(['Pulse', 'Spin', 'Grow or shrink', 'Transparency']);
    expect(current.options?.find((option) => option.label === 'Spin')?.state.active).toBe(true);
    expect(state('animation', { amount: 90 }).enabled).toBe(true);
    expect(state('animation', { effect: 'pulse', amount: 90 } as never).disabledReason?.code).toBe('invalid-arguments');
    expect(state('animation', { animationId: 'e3', durationMs: 900 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('animation', { animationId: 'e3', trigger: 'withPrevious' }).enabled).toBe(true);
    expect(state('animation', { animationId: 'e3', class: 'exit' }).enabled).toBe(true);
    expect(state('animation', undefined, { shapeIds: [] }).disabledReason?.code).toBe('animation-required');
    expect(state('removeAnimation', null, { shapeIds: ['picture'] }).disabledReason?.code).toBe('animation-required');
    expect(state('removeAnimation', null, { shapeIds: ['title'] }).enabled).toBe(true);
    expect(state('moveAnimation', { by: -1 }).value).toBe(1);
    expect(state('moveAnimation', { animationId: 'e1', by: -1 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('moveAnimation', { index: 3 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('moveAnimation', { index: 2, by: 1 } as never).disabledReason?.code).toBe('invalid-arguments');
  });
});
