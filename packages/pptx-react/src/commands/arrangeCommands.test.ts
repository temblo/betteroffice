import { describe, expect, test } from 'bun:test';
import type { PresentationCommandArrangementState } from '@betteroffice/pptx/worker';
import { evaluatePptxCommand, LINE_ARROWS, LINE_DASHES, OBJECT_ALIGNMENTS } from './evaluate';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';
import { geometryEntry } from '../worker/peerlessArrangeCommands';

const item = (shapeId: string, overrides: Partial<PresentationCommandArrangementState['items'][number]> = {}) => ({
  shapeId, rect: { x: 127_000, y: 254_000, width: 1_270_000, height: 635_000 }, rotation: 0, flipH: false, flipV: false,
  lockAspect: false, group: false, topLevel: true, formattable: true, ...overrides,
});

function arrangement(overrides: Partial<PresentationCommandArrangementState> = {}): PresentationCommandArrangementState {
  return { shapeIds: ['a', 'b'], topLevelIds: ['a', 'b'], x: 127_000, y: null, width: 1_270_000, height: 635_000,
    rotation: 30, flipH: false, flipV: null, lockAspect: false, dash: 'dash', headEnd: 'none', tailEnd: 'triangle',
    canGroup: true, canUngroup: false, canTransform: true, items: [item('a'), item('b', { flipV: true })], ...overrides };
}

function state<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K] | undefined,
  shapes: PresentationCommandArrangementState | null = arrangement()) {
  const base = testEnvironment();
  return evaluatePptxCommand(id, args, testEnvironment({
    shape: shapes ? { ...base.shape!, arrangement: shapes } : null,
  }));
}

describe('arrangement commands', () => {
  test('need a writable selected shape', () => {
    for (const [id, args] of [['rotate', { by: 90 }], ['flip', { axis: 'horizontal' }], ['align', { value: 'alignLeft' }],
      ['group', null], ['ungroup', null], ['shapeGeometry', { x: 10 }], ['duplicate', null],
      ['shapeStrokeDash', { dash: 'dash' }], ['shapeArrows', { value: { start: 'none', end: 'triangle' } }]] as const) {
      expect(state(id, args as never, null).disabledReason?.code).toBe('shape-required');
      expect(evaluatePptxCommand(id, args as never, testEnvironment({ readOnly: true })).disabledReason?.code).toBe('read-only');
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument).toBe(true);
    }
    expect(state('align', { value: 'alignLeft' }, null).disabledReason?.message).toBe('Select a shape or picture first.');
  });

  test('rotation and flips report the selection, mixed when it differs', () => {
    expect(state('rotate', undefined)).toMatchObject({ enabled: true, value: 30 });
    expect(state('rotate', undefined).options?.map((option) => option.args)).toEqual([{ by: 90 }, { by: -90 }]);
    expect(state('rotate', { to: 390 }).active).toBe(true);
    expect(state('rotate', { by: Number.NaN }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('flip', undefined).value).toEqual({ horizontal: false, vertical: null });
    expect(state('flip', { axis: 'vertical' }).active).toBe('mixed');
    expect(state('flip', { axis: 'horizontal' }).active).toBe(false);
    expect(state('rotate', { by: 90 }, arrangement({ canTransform: false })).disabledReason?.code).toBe('unsupported-selection');
  });

  test('align offers every edge and distributing needs three shapes', () => {
    expect(state('align', undefined).options?.map((option) => option.args.value))
      .toEqual(OBJECT_ALIGNMENTS.map((entry) => entry.value));
    expect(state('align', { value: 'distributeVertically' }).disabledReason?.code).toBe('more-shapes-required');
    expect(state('align', { value: 'distributeVertically' }, arrangement({ shapeIds: ['a'], topLevelIds: ['a'] })).enabled).toBe(true);
    expect(state('align', { value: 'alignTop' }, arrangement({ topLevelIds: [] })).disabledReason?.code).toBe('unsupported-selection');
    expect(state('align', { value: 'sideways' as never }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('group and ungroup follow what the selection allows', () => {
    expect(state('group', null).enabled).toBe(true);
    expect(state('group', null, arrangement({ canGroup: false, topLevelIds: ['a'] })).disabledReason?.code).toBe('more-shapes-required');
    expect(state('group', null, arrangement({ canGroup: false })).disabledReason?.code).toBe('unsupported-selection');
    expect(state('ungroup', null).disabledReason?.code).toBe('group-required');
    expect(state('ungroup', null, arrangement({ canUngroup: true })).enabled).toBe(true);
    expect(state('duplicate', null, arrangement({ topLevelIds: [] })).disabledReason?.code).toBe('unsupported-selection');
    expect(PPTX_COMMAND_DESCRIPTORS.duplicate.shortcuts.map((shortcut) => shortcut.chord)).toEqual(['Mod+D']);
  });

  test('geometry reports points and mixed fields and sets what it is given', () => {
    expect(state('shapeGeometry', undefined).value).toEqual({ x: 10, y: null, width: 100, height: 50, rotation: 30, lockAspect: false });
    expect(state('shapeGeometry', { width: -1 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('shapeGeometry', { depth: 3 } as never).disabledReason?.code).toBe('invalid-arguments');
    expect(geometryEntry(item('a'), { x: 20, width: 200 })).toEqual({ shapeId: 'a',
      rect: { x: 254_000, y: 254_000, width: 2_540_000, height: 635_000 } });
    expect(geometryEntry(item('a', { lockAspect: true }), { width: 200 })?.rect).toMatchObject({ width: 2_540_000, height: 1_270_000 });
    expect(geometryEntry(item('a'), { height: 100, lockAspect: true })?.rect).toMatchObject({ width: 2_540_000, height: 1_270_000 });
    expect(geometryEntry(item('a'), { rotation: -90 })).toEqual({ shapeId: 'a', rotationDeg: 270 });
    expect(geometryEntry(item('a'), {})).toBeNull();
  });

  test('line dashes and arrows report the selection and offer presets', () => {
    expect(state('shapeStrokeDash', undefined)).toMatchObject({ enabled: true, value: 'dash' });
    expect(state('shapeStrokeDash', undefined).options).toHaveLength(LINE_DASHES.length);
    expect(state('shapeStrokeDash', { dash: 'dash' }).active).toBe(true);
    expect(state('shapeArrows', undefined).value).toEqual({ start: 'none', end: 'triangle' });
    expect(state('shapeArrows', { value: { start: 'none', end: 'triangle' } }).active).toBe(true);
    expect(state('shapeArrows', undefined).options).toHaveLength(LINE_ARROWS.length);
    expect(state('shapeArrows', undefined, arrangement({ tailEnd: null })).value).toBeNull();
    expect(state('shapeArrows', { value: { start: 'none', end: 'spiral' as never } }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('shapeStrokeDash', { dash: 'dash' }, arrangement({ items: [item('a', { formattable: false })] }))
      .disabledReason?.code).toBe('unsupported-selection');
  });

  test('the line tool is a tool choice', () => {
    expect(state('tool', { value: 'line' }).enabled).toBe(true);
    expect(state('tool', undefined).options?.some((option) => option.args.value === 'line')).toBe(true);
  });
});
