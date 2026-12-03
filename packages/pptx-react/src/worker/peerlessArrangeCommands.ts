import type { PptxEditStep, ShapeRect, ShapeStroke, ShapeTransformEntry } from '@betteroffice/pptx';
import type { PresentationCommandAck, PresentationCommandArrangedShape, PresentationCommandArrangementState } from '@betteroffice/pptx/worker';
import { parentPoint, parentVector, slideBox } from '@betteroffice/pptx/worker';
import { DUPLICATE_OFFSET_EMU, EMU_PER_POINT, normalizedDegrees } from '../commands/evaluate';
import type { PptxCommandArgs } from '../commands/types';
import { invokePeerless } from './peerlessObjectCommands';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export type PeerlessArrangeAction =
  | { kind: 'rotate'; args: PptxCommandArgs['rotate'] }
  | { kind: 'flip'; axis: PptxCommandArgs['flip']['axis'] }
  | { kind: 'align'; value: PptxCommandArgs['align']['value']; relative?: PptxCommandArgs['align']['relative'] }
  | { kind: 'group' }
  | { kind: 'ungroup' }
  | { kind: 'duplicate' }
  | { kind: 'remove' }
  | { kind: 'geometry'; args: PptxCommandArgs['shapeGeometry'] }
  | { kind: 'stroke'; stroke: ShapeStroke }
  | { kind: 'move'; dx: number; dy: number };

/** The geometry entry `args` gives one shape, or `null` when it changes nothing. */
export function geometryEntry(item: PresentationCommandArrangedShape, args: PptxCommandArgs['shapeGeometry']): ShapeTransformEntry | null {
  const entry: ShapeTransformEntry = { shapeId: item.shapeId };
  const emu = (points: number) => Math.round(points * EMU_PER_POINT);
  const lock = args.lockAspect ?? item.lockAspect;
  if (item.rect && (args.x !== undefined || args.y !== undefined || args.width !== undefined || args.height !== undefined)) {
    const rect = { ...item.rect };
    if (args.x !== undefined) rect.x = emu(args.x);
    if (args.y !== undefined) rect.y = emu(args.y);
    const ratio = item.rect.height > 0 && item.rect.width > 0 ? item.rect.height / item.rect.width : null;
    if (args.width !== undefined) {
      rect.width = emu(args.width);
      if (lock && args.height === undefined && ratio !== null) rect.height = Math.round(rect.width * ratio);
    }
    if (args.height !== undefined) {
      rect.height = emu(args.height);
      if (lock && args.width === undefined && ratio !== null) rect.width = Math.round(rect.height / ratio);
    }
    entry.rect = rect;
  }
  if (args.rotation !== undefined) entry.rotationDeg = normalizedDegrees(args.rotation);
  if (args.lockAspect !== undefined) entry.aspectRatioLocked = args.lockAspect;
  return Object.keys(entry).length > 1 ? entry : null;
}

/** The box a shape covers on the slide once turned, in slide EMU. */
function slideBounds(item: PresentationCommandArrangedShape): ShapeRect | null {
  const rect = item.rect;
  if (!rect) return null;
  const turn = (item.rotation * Math.PI) / 180;
  const halfWidth = Math.abs(rect.width / 2 * Math.cos(turn)) + Math.abs(rect.height / 2 * Math.sin(turn));
  const halfHeight = Math.abs(rect.width / 2 * Math.sin(turn)) + Math.abs(rect.height / 2 * Math.cos(turn));
  const center = { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
  return slideBox(item.parentSpace, { x: center.x - halfWidth, y: center.y - halfHeight, width: halfWidth * 2, height: halfHeight * 2 });
}

/** Flips each shape in place as PowerPoint does, mirrored with its turn reversed; several shapes also trade
 * places across the box around them. */
export function flipEntries(items: readonly PresentationCommandArrangedShape[], axis: 'horizontal' | 'vertical'): ShapeTransformEntry[] {
  const horizontal = axis === 'horizontal';
  const boxes = items.map(slideBounds);
  const known = boxes.filter((box): box is ShapeRect => box !== null);
  const low = Math.min(...known.map((box) => horizontal ? box.x : box.y));
  const high = Math.max(...known.map((box) => horizontal ? box.x + box.width : box.y + box.height));
  return items.map((item, index) => {
    const entry: ShapeTransformEntry = horizontal ? { shapeId: item.shapeId, flipH: !item.flipH }
      : { shapeId: item.shapeId, flipV: !item.flipV };
    if (item.rotation) entry.rotationDeg = (360 - item.rotation) % 360;
    const box = boxes[index];
    if (items.length > 1 && item.rect && box && item.movable) {
      const center = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
      const mirrored = horizontal ? { x: low + high - center.x, y: center.y } : { x: center.x, y: low + high - center.y };
      const own = parentPoint(item.parentSpace, mirrored.x, mirrored.y);
      const rect = { ...item.rect, x: Math.round(own.x - item.rect.width / 2), y: Math.round(own.y - item.rect.height / 2) };
      if (rect.x !== item.rect.x || rect.y !== item.rect.y) entry.rect = rect;
    }
    return entry;
  });
}

/** Whether every selected shape is at the top of the slide, which align, group and duplicate need. */
export function topLevelSelection(shapes: PresentationCommandArrangementState): boolean {
  return shapes.topLevelIds.length > 0 && shapes.topLevelIds.length === shapes.shapeIds.length;
}

/** The shapes Delete removes: the arrangement's, or the one selected object. */
export function deletedShapeIds(shapes: PresentationCommandArrangementState | undefined, selected: string | null): string[] {
  return shapes?.shapeIds.length ? shapes.shapeIds : selected ? [selected] : [];
}

/** One undo step over the selected shapes; `null` without a shape selection. */
export async function peerlessArrangeCommand(run: PeerlessPresentation, action: PeerlessArrangeAction): Promise<PresentationCommandAck | null> {
  await run.store.fence();
  run.require();
  const view = run.store.getSnapshot();
  const shapes = view.editState.object?.arrangement;
  const slideId = view.selection?.kind === 'object' ? view.selection.slideId : null;
  if (action.kind === 'remove') {
    const ids = deletedShapeIds(shapes, view.selection?.kind === 'object' ? view.selection.shapeId : null);
    return slideId && ids.length ? invokePeerless(run, { method: 'removeShapes', args: [slideId, ids] }) : null;
  }
  if (!shapes || !slideId) return null;
  const entries = (entry: (item: PresentationCommandArrangedShape) => ShapeTransformEntry | null) => {
    const list = shapes.items.map(entry).filter((value): value is ShapeTransformEntry => value !== null);
    return list.length ? invokePeerless(run, { method: 'setShapeTransforms', args: [slideId, list] }) : null;
  };
  switch (action.kind) {
    case 'rotate': {
      const { args } = action;
      return entries((item) => ({ shapeId: item.shapeId,
        rotationDeg: normalizedDegrees('by' in args ? item.rotation + args.by : args.to) }));
    }
    case 'flip': {
      const flips = flipEntries(shapes.items, action.axis);
      return flips.length ? invokePeerless(run, { method: 'setShapeTransforms', args: [slideId, flips] }) : null;
    }
    case 'geometry':
      return entries((item) => geometryEntry(item, action.args));
    case 'move':
      return entries((item) => {
        if (!item.rect || !item.movable) return null;
        const own = parentVector(item.parentSpace, action.dx, action.dy);
        return { shapeId: item.shapeId, rect: { ...item.rect, x: item.rect.x + Math.round(own.x), y: item.rect.y + Math.round(own.y) } };
      });
    case 'align':
      if (!topLevelSelection(shapes)) return null;
      return invokePeerless(run, { method: 'arrangeShapes', args: action.relative
        ? [slideId, shapes.topLevelIds, action.value, action.relative] : [slideId, shapes.topLevelIds, action.value] });
    case 'group':
      if (!topLevelSelection(shapes)) return null;
      return invokePeerless(run, { method: 'groupShapes', args: [slideId, shapes.topLevelIds] });
    case 'ungroup':
      return invokePeerless(run, { method: 'ungroupShapes', args: [slideId,
        shapes.items.filter((item) => item.group && item.topLevel).map((item) => item.shapeId)] });
    case 'duplicate':
      if (!topLevelSelection(shapes)) return null;
      return invokePeerless(run, { method: 'duplicateShapes', args: [slideId, shapes.topLevelIds, DUPLICATE_OFFSET_EMU, DUPLICATE_OFFSET_EMU] });
    case 'stroke': {
      const targets = shapes.items.filter((item) => item.formattable);
      if (targets.length === 1) {
        return invokePeerless(run, { method: 'setShapeStroke', args: [slideId, targets[0]!.shapeId, action.stroke] });
      }
      const steps: PptxEditStep[] = targets.map((item) => ({ op: 'setShapeStroke', target: { slideId, shapeId: item.shapeId },
        stroke: action.stroke }));
      const { version } = await run.client.flush();
      run.require();
      return run.store.dispatch({ kind: 'applyEdits', payload: { request: { expectVersion: version, steps },
        inputTime: performance.now(), undoGroup: 'object' } });
    }
  }
}
