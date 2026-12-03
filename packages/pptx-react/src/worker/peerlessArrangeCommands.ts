import type { PptxEditStep, ShapeStroke, ShapeTransformEntry } from '@betteroffice/pptx';
import type { PresentationCommandAck, PresentationCommandArrangedShape } from '@betteroffice/pptx/worker';
import { DUPLICATE_OFFSET_EMU, EMU_PER_POINT, normalizedDegrees } from '../commands/evaluate';
import type { PptxCommandArgs } from '../commands/types';
import { invokePeerless } from './peerlessObjectCommands';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export type PeerlessArrangeAction =
  | { kind: 'rotate'; args: PptxCommandArgs['rotate'] }
  | { kind: 'flip'; axis: PptxCommandArgs['flip']['axis'] }
  | { kind: 'align'; value: PptxCommandArgs['align']['value'] }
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

/** One undo step over the selected shapes; `null` without a shape selection. */
export async function peerlessArrangeCommand(run: PeerlessPresentation, action: PeerlessArrangeAction): Promise<PresentationCommandAck | null> {
  await run.store.fence();
  run.require();
  const view = run.store.getSnapshot();
  const shapes = view.editState.object?.arrangement;
  const slideId = view.selection?.kind === 'object' ? view.selection.slideId : null;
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
    case 'flip':
      return entries((item) => action.axis === 'horizontal'
        ? { shapeId: item.shapeId, flipH: !item.flipH } : { shapeId: item.shapeId, flipV: !item.flipV });
    case 'geometry':
      return entries((item) => geometryEntry(item, action.args));
    case 'move':
      return entries((item) => item.rect && item.topLevel
        ? { shapeId: item.shapeId, rect: { ...item.rect, x: item.rect.x + action.dx, y: item.rect.y + action.dy } } : null);
    case 'align':
      return invokePeerless(run, { method: 'arrangeShapes', args: [slideId, shapes.topLevelIds, action.value] });
    case 'group':
      return invokePeerless(run, { method: 'groupShapes', args: [slideId, shapes.topLevelIds] });
    case 'ungroup':
      return invokePeerless(run, { method: 'ungroupShapes', args: [slideId,
        shapes.items.filter((item) => item.group && item.topLevel).map((item) => item.shapeId)] });
    case 'duplicate':
      return invokePeerless(run, { method: 'duplicateShapes', args: [slideId, shapes.topLevelIds, DUPLICATE_OFFSET_EMU, DUPLICATE_OFFSET_EMU] });
    case 'remove':
      return invokePeerless(run, { method: 'removeShapes', args: [slideId, shapes.shapeIds] });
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
