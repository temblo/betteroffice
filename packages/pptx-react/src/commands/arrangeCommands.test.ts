import { describe, expect, test } from 'bun:test';
import type { PresentationCommandArrangementState } from '@betteroffice/pptx/worker';
import { evaluatePptxCommand, LINE_ARROWS, LINE_DASHES, OBJECT_ALIGNMENTS } from './evaluate';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';
import { deletedShapeIds, flipEntries, geometryEntry, topLevelSelection } from '../worker/peerlessArrangeCommands';
import { objectSteps } from '../worker/peerlessObjectCommands';
import { lineEntry, memberMoves, rotationEntry } from '../worker/usePeerlessArrangeGestures';
import type { PresentationCommandObjectSelection } from '@betteroffice/pptx/worker';

const item = (shapeId: string, overrides: Partial<PresentationCommandArrangementState['items'][number]> = {}) => ({
  shapeId, rect: { x: 127_000, y: 254_000, width: 1_270_000, height: 635_000 }, rotation: 0, flipH: false, flipV: false,
  lockAspect: false, group: false, topLevel: true, formattable: true, geometry: 'rect', adjustments: {}, movable: true,
  ...overrides,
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
    expect(state('align', undefined).options?.filter((option) => !option.args.relative).map((option) => option.args.value))
      .toEqual(OBJECT_ALIGNMENTS.map((entry) => entry.value));
    expect(state('align', { value: 'distributeVertically' }).disabledReason?.code).toBe('more-shapes-required');
    expect(state('align', { value: 'distributeVertically' }, arrangement({ shapeIds: ['a'], topLevelIds: ['a'] })).enabled).toBe(true);
    expect(state('align', { value: 'alignTop' }, arrangement({ topLevelIds: [] })).disabledReason?.code).toBe('unsupported-selection');
    expect(state('align', { value: 'sideways' as never }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('group and ungroup follow what the selection allows', () => {
    expect(state('group', null).enabled).toBe(true);
    expect(state('group', null, arrangement({ canGroup: false, shapeIds: ['a'], topLevelIds: ['a'] })).disabledReason?.code)
      .toBe('more-shapes-required');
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

  test('a selection mixing a group child with other shapes cannot group, align or duplicate', () => {
    const mixed = arrangement({ shapeIds: ['a', 'child'], topLevelIds: ['a'], canGroup: false,
      items: [item('a'), item('child', { topLevel: false })] });
    for (const [id, args] of [['group', null], ['align', { value: 'alignLeft' }], ['duplicate', null]] as const) {
      expect(state(id, args as never, mixed).disabledReason?.code).toBe('unsupported-selection');
    }
    expect(topLevelSelection(mixed)).toBe(false);
    expect(topLevelSelection(arrangement())).toBe(true);
  });

  test('align offers the slide as the reference for several shapes', () => {
    const options = state('align', undefined).options!.map((option) => option.args);
    expect(options).toContainEqual({ value: 'alignLeft', relative: 'slide' });
    expect(options.filter((option) => option.relative === 'slide')).toHaveLength(OBJECT_ALIGNMENTS.length);
    expect(state('align', undefined, arrangement({ shapeIds: ['a'], topLevelIds: ['a'] })).options!
      .some((option) => option.args.relative)).toBe(false);
    expect(state('align', { value: 'distributeVertically', relative: 'slide' }).enabled).toBe(true);
    expect(state('align', { value: 'alignLeft', relative: 'sideways' as never }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('z-order moves several top-level shapes but not a mix with group children', () => {
    expect(state('zOrder', { value: 'front' }).enabled).toBe(true);
    expect(state('zOrder', { value: 'front' }, arrangement({ topLevelIds: ['a'] })).disabledReason?.code).toBe('unsupported-selection');
    expect(objectSteps('s', arrangement(), 'rect', { kind: 'zOrder', value: 'back' }))
      .toEqual([{ op: 'reorderShapes', target: { slideId: 's' }, shapeIds: ['a', 'b'], order: 'back' }]);
    expect(objectSteps('s', arrangement({ topLevelIds: ['a'] }), 'rect', { kind: 'zOrder', value: 'back' })).toBeNull();
  });

  test('fill, outline and adjustments reach every selected preset shape, inside groups too', () => {
    const shapes = arrangement({ shapeIds: ['a', 'child', 'picture'], topLevelIds: ['a', 'picture'],
      items: [item('a', { adjustments: { adj: 0.1, adj2: 0.3 } }), item('child', { topLevel: false, geometry: 'ellipse' }),
        item('picture', { formattable: false, geometry: null })] });
    expect(objectSteps('s', shapes, 'rect', { kind: 'fill', color: '#ff0000' })).toEqual([
      { op: 'setShapeFill', target: { slideId: 's', shapeId: 'a' }, color: '#ff0000' },
      { op: 'setShapeFill', target: { slideId: 's', shapeId: 'child' }, color: '#ff0000' }]);
    expect(objectSteps('s', shapes, 'rect', { kind: 'strokeWidth', points: 3 })?.map((step) => step.op))
      .toEqual(['setShapeStroke', 'setShapeStroke']);
    expect(objectSteps('s', shapes, 'rect', { kind: 'adjust', name: 'adj', value: 0.4 })).toEqual([
      { op: 'setShapeAdjust', target: { slideId: 's', shapeId: 'a' }, adjustments: { adj: 0.4, adj2: 0.3 } }]);
  });

  test('flipping turns a turned shape the other way and mirrors several shapes across their box', () => {
    expect(flipEntries([item('a', { rotation: 30 })], 'horizontal')).toEqual([{ shapeId: 'a', flipH: true, rotationDeg: 330 }]);
    expect(flipEntries([item('a', { rotation: 90, flipV: true })], 'vertical')).toEqual([{ shapeId: 'a', flipV: false, rotationDeg: 270 }]);
    const left = item('left', { rect: { x: 0, y: 0, width: 100, height: 50 } });
    const right = item('right', { rect: { x: 300, y: 10, width: 200, height: 50 } });
    expect(flipEntries([left, right], 'horizontal')).toEqual([
      { shapeId: 'left', flipH: true, rect: { x: 400, y: 0, width: 100, height: 50 } },
      { shapeId: 'right', flipH: true, rect: { x: 0, y: 10, width: 200, height: 50 } }]);
    expect(flipEntries([left, right], 'vertical')).toEqual([
      { shapeId: 'left', flipV: true, rect: { x: 0, y: 10, width: 100, height: 50 } },
      { shapeId: 'right', flipV: true, rect: { x: 300, y: 0, width: 200, height: 50 } }]);
  });

  test('delete always deletes the selected object', () => {
    expect(deletedShapeIds(undefined, 'only')).toEqual(['only']);
    expect(deletedShapeIds(arrangement(), 'a')).toEqual(['a', 'b']);
    expect(deletedShapeIds(undefined, null)).toEqual([]);
  });

  test('gestures write each shape in its own group space', () => {
    const turned = { matrix: [0, 0.5, -1, 0, 1000, 0] as [number, number, number, number, number, number], rotationDeg: 90, mirrored: false };
    const object: PresentationCommandObjectSelection = { kind: 'object', slideId: 's', shapeId: 'child', storyId: '',
      anchor: 0, focus: 0, affinity: 'downstream', token: 't', bounds: { x: 0, y: 0, width: 10, height: 10 },
      rect: { x: 100, y: 200, width: 40, height: 20 }, canMove: true, canResize: false, units: { x: 10, y: 10 },
      rotationDeg: 120, parentSpace: turned, members: [
        { shapeId: 'child', token: 't', bounds: { x: 0, y: 0, width: 1, height: 1 }, rect: { x: 100, y: 200, width: 40, height: 20 },
          canMove: true, parentSpace: turned },
        { shapeId: 'top', token: 'u', bounds: { x: 0, y: 0, width: 1, height: 1 }, rect: { x: 0, y: 0, width: 40, height: 20 }, canMove: true },
        { shapeId: 'held', token: 'v', bounds: { x: 0, y: 0, width: 1, height: 1 }, rect: { x: 0, y: 0, width: 40, height: 20 }, canMove: false },
      ] };
    expect(memberMoves(object, { x: 2, y: 3 })).toEqual([
      { shapeId: 'child', rect: { x: 160, y: 180, width: 40, height: 20 } },
      { shapeId: 'top', rect: { x: 20, y: 30, width: 40, height: 20 } },
    ]);
    expect(rotationEntry(object, 135)).toEqual({ shapeId: 'child', rotationDeg: 45 });
    expect(rotationEntry({ ...object, parentSpace: { ...turned, mirrored: true } }, 135)).toEqual({ shapeId: 'child', rotationDeg: 315 });
    expect(lineEntry(object, [{ x: 100, y: 0 }, { x: 100, y: 10 }])).toEqual({ shapeId: 'child',
      rect: { x: 0, y: 0, width: 200, height: 0 }, flipH: false, flipV: false, rotationDeg: 0 });
  });
});
