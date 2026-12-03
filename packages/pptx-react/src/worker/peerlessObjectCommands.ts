import { ProposalPictureMediaTooLargeError } from '@betteroffice/pptx';
import type { PptxEditStep } from '@betteroffice/pptx';
import type { PresentationCommandAck, PresentationCommandArrangementState, PresentationCommandMutation } from '@betteroffice/pptx/worker';
import type { PptxCommandArgs } from '../commands/types';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export function invokePeerless(run: PeerlessPresentation, mutation: PresentationCommandMutation,
  options?: { reportRefusal?: boolean }): Promise<PresentationCommandAck> {
  run.require();
  if (mutation.method === 'propose' && Array.isArray(mutation.args[2])) {
    let totalBytes = 0;
    for (const edit of mutation.args[2]) {
      if (!edit || edit.type !== 'addPicture' || typeof edit.draft?.mediaBase64 !== 'string') continue;
      let bytes: number;
      try { bytes = atob(edit.draft.mediaBase64).length; }
      catch { continue; }
      totalBytes += bytes;
    }
    if (totalBytes > 8 * 1024 * 1024) throw new ProposalPictureMediaTooLargeError(totalBytes);
  }
  return run.store.dispatch({ kind: 'invoke', payload: { ...mutation, inputTime: performance.now(), undoGroup: 'object' } }, options);
}

export type PeerlessObjectAction =
  { kind: 'fill'; color: string | null } | { kind: 'strokeColor'; color: string | null } |
  { kind: 'strokeWidth'; points: number | null } | { kind: 'adjust'; name: string; value: number } |
  { kind: 'zOrder'; value: PptxCommandArgs['zOrder']['value'] } | { kind: 'remove' };

/** One batch over every selected shape the action reaches; `null` when it reaches none. */
export function objectSteps(slideId: string, shapes: PresentationCommandArrangementState, primaryGeometry: string | null,
  action: PeerlessObjectAction): PptxEditStep[] | null {
  const targets = shapes.items.filter((item) => item.formattable);
  const target = (shapeId: string) => ({ slideId, shapeId });
  let steps: PptxEditStep[];
  switch (action.kind) {
    case 'fill':
      steps = targets.map((item) => ({ op: 'setShapeFill', target: target(item.shapeId), color: action.color }));
      break;
    case 'strokeColor': case 'strokeWidth': {
      const stroke = action.kind === 'strokeColor' ? action.color === null ? {} : { color: action.color }
        : action.points === null ? {} : { widthPt: action.points };
      steps = targets.map((item) => ({ op: 'setShapeStroke', target: target(item.shapeId), stroke }));
      break;
    }
    case 'adjust':
      steps = targets.filter((item) => item.geometry === primaryGeometry && item.geometry !== 'custom')
        .map((item) => ({ op: 'setShapeAdjust', target: target(item.shapeId),
          adjustments: { ...item.adjustments, [action.name]: action.value } }));
      break;
    case 'zOrder':
      if (shapes.topLevelIds.length !== shapes.shapeIds.length) return null;
      steps = [{ op: 'reorderShapes', target: { slideId }, shapeIds: shapes.topLevelIds, order: action.value }];
      break;
    case 'remove':
      return null;
  }
  return steps.length ? steps : null;
}

export async function peerlessObjectCommand(run: PeerlessPresentation, action: PeerlessObjectAction) {
  const selected = run.store.getSnapshot().selection;
  if (selected?.kind !== 'object') return null;
  await run.store.fence();
  run.require();
  const view = run.store.getSnapshot();
  if (view.selection?.kind !== 'object' || view.selection.shapeId !== selected.shapeId || view.selection.slideId !== selected.slideId) return null;
  const ids = [selected.slideId, selected.shapeId] as const;
  const context = view.editState.object;
  const shapes = context?.arrangement;
  if (shapes && shapes.shapeIds.length > 1 && action.kind !== 'remove') {
    const steps = objectSteps(selected.slideId, shapes, context.geometry, action);
    if (!steps) return null;
    const { version } = await run.client.flush();
    run.require();
    return run.store.dispatch({ kind: 'applyEdits', payload: { request: { expectVersion: version, steps },
      inputTime: performance.now(), undoGroup: 'object' } });
  }
  let mutation: PresentationCommandMutation;
  switch (action.kind) {
    case 'fill': mutation = { method: 'setShapeFill', args: [...ids, action.color] }; break;
    case 'strokeColor': mutation = { method: 'setShapeStroke', args: [...ids, action.color === null ? {} : { color: action.color }] }; break;
    case 'strokeWidth': mutation = { method: 'setShapeStroke', args: [...ids, action.points === null ? {} : { widthPt: action.points }] }; break;
    case 'adjust': mutation = { method: 'setShapeAdjust', args: [...ids,
      { ...context?.adjustments, [action.name]: action.value }] }; break;
    case 'remove': mutation = { method: 'removeShape', args: [...ids] }; break;
    case 'zOrder': {
      const method = { front: 'bringShapeToFront', forward: 'bringShapeForward', backward: 'sendShapeBackward', back: 'sendShapeToBack' } as const;
      mutation = { method: method[action.value], args: [...ids] }; break;
    }
  }
  return invokePeerless(run, mutation);
}
