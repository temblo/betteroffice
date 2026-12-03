import { useCallback, useEffect, useRef, type PointerEvent, type RefObject } from 'react';
import type { ShapeRect, ShapeTransformEntry } from '@betteroffice/pptx';
import type { PresentationCommandFrameTag, PresentationCommandObjectSelection } from '@betteroffice/pptx/worker';
import { ownRotation, parentPoint, parentVector } from '@betteroffice/pptx/worker';
import { passedDragThreshold, slidePoint, type SlidePoint } from '../interactions';
import { hitConfirmedGeometry, setPeerlessGestureActive, type PeerlessViewStore } from './peerlessViewStore';
import { invokePeerless } from './peerlessObjectCommands';
import { lineEnds, selectionFrame } from './PeerlessShapeOverlay';
import { snapLine } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/** What an arrangement gesture shows before it commits, in canvas pixels and degrees. */
export interface PeerlessArrangePreview {
  marquee?: ShapeRect;
  delta?: SlidePoint;
  rotation?: number;
  line?: { start: SlidePoint; end: SlidePoint };
}

export interface PeerlessArrangePreviewStore {
  getSnapshot(): PeerlessArrangePreview | null;
  subscribe(listener: () => void): () => void;
}

type Gesture = {
  pointerId: number;
  element: HTMLElement;
  frame: PresentationCommandFrameTag;
  client: SlidePoint;
  start: SlidePoint;
  scale: number;
  dragging: boolean;
} & (
  | { kind: 'rotate'; object: PresentationCommandObjectSelection; center: SlidePoint; rotation: number }
  | { kind: 'end'; object: PresentationCommandObjectSelection; which: 'start' | 'end'; ends: [SlidePoint, SlidePoint] }
  | { kind: 'members'; object: PresentationCommandObjectSelection; delta: SlidePoint }
  | { kind: 'marquee'; additive: boolean; area: ShapeRect }
);

const ROTATION_STEP = 15;

/** The angle a rotation handle at `point` gives a shape centered on `center`, 0 straight up. */
export function handleRotation(center: SlidePoint, point: SlidePoint, snap: boolean): number {
  const degrees = Math.atan2(point.y - center.y, point.x - center.x) * 180 / Math.PI + 90;
  const rounded = snap ? Math.round(degrees / ROTATION_STEP) * ROTATION_STEP : Math.round(degrees * 10) / 10;
  return ((rounded % 360) + 360) % 360;
}

/** The rectangle and flips of a line from `start` to `end`, in EMU. */
export function lineGeometry(start: SlidePoint, end: SlidePoint): { rect: ShapeRect; flipH: boolean; flipV: boolean } {
  return { rect: { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y), width: Math.abs(end.x - start.x),
    height: Math.abs(end.y - start.y) }, flipH: end.x < start.x, flipV: end.y < start.y };
}

/** The moves a drag by `delta` canvas pixels gives the selected shapes, each in its own parent's space. */
export function memberMoves(object: PresentationCommandObjectSelection, delta: SlidePoint): ShapeTransformEntry[] {
  const { units } = object;
  return (object.members ?? []).flatMap((member) => {
    if (!member.canMove || !member.rect) return [];
    const own = parentVector(member.parentSpace, delta.x * units.x, delta.y * units.y);
    const dx = Math.round(own.x);
    const dy = Math.round(own.y);
    return dx === 0 && dy === 0 ? [] : [{ shapeId: member.shapeId, rect: { ...member.rect, x: member.rect.x + dx, y: member.rect.y + dy } }];
  });
}

/** The rotation a shape keeps for its groups to draw it turned by `rotation` degrees. */
export function rotationEntry(object: PresentationCommandObjectSelection, rotation: number): ShapeTransformEntry {
  return { shapeId: object.shapeId, rotationDeg: ownRotation(object.parentSpace, rotation) };
}

/** A line drawn between two canvas points, in its own parent's space; `null` when the ends meet. */
export function lineEntry(object: PresentationCommandObjectSelection, ends: readonly [SlidePoint, SlidePoint]): ShapeTransformEntry | null {
  const { units } = object;
  const [start, end] = ends.map((point) => {
    const own = parentPoint(object.parentSpace, point.x * units.x, point.y * units.y);
    return { x: Math.round(own.x), y: Math.round(own.y) };
  }) as [SlidePoint, SlidePoint];
  if (start.x === end.x && start.y === end.y) return null;
  return { shapeId: object.shapeId, ...lineGeometry(start, end), rotationDeg: 0 };
}

export function usePeerlessArrangeGestures(store: PeerlessViewStore | null, {
  canvas, presentation,
}: { canvas: RefObject<HTMLCanvasElement | null>; presentation: PeerlessPresentation | null }) {
  const gesture = useRef<Gesture | null>(null);
  const value = useRef<PeerlessArrangePreview | null>(null);
  const listeners = useRef(new Set<() => void>());
  const preview = useRef<PeerlessArrangePreviewStore>({
    getSnapshot: () => value.current,
    subscribe: (listener) => {
      listeners.current.add(listener);
      return () => { listeners.current.delete(listener); };
    },
  });
  const setPreview = useCallback((next: PeerlessArrangePreview | null) => {
    if (value.current === next) return;
    value.current = next;
    for (const listener of listeners.current) listener();
  }, []);
  const cancel = useCallback(() => {
    const current = gesture.current;
    gesture.current = null;
    if (current) {
      current.element.releasePointerCapture?.(current.pointerId);
      if (store) setPeerlessGestureActive(store, 'arrange', false);
    }
    setPreview(null);
  }, [store, setPreview]);
  useEffect(() => {
    window.addEventListener('blur', cancel);
    return () => { window.removeEventListener('blur', cancel); cancel(); };
  }, [cancel]);

  const position = useCallback((event: PointerEvent<HTMLElement>): SlidePoint | null => {
    const confirmed = presentation?.getVisualSnapshot()?.view.confirmed;
    return canvas.current && confirmed
      ? slidePoint(canvas.current.getBoundingClientRect(), confirmed.displayList, event.clientX, event.clientY) : null;
  }, [canvas, presentation]);

  const begin = (event: PointerEvent<HTMLElement>, next: Gesture) => {
    gesture.current = next;
    event.preventDefault();
    event.currentTarget.focus();
    if (next.kind !== 'marquee') hold(next);
    return true;
  };
  const hold = (current: Gesture) => {
    if (store) setPeerlessGestureActive(store, 'arrange', true);
    current.element.setPointerCapture?.(current.pointerId);
  };

  const onPointerDown = useCallback((event: PointerEvent<HTMLElement>): boolean => {
    if (!store || !presentation?.selectionEnabled || !canvas.current || event.button !== 0 || event.isPrimary === false) return false;
    const view = store.getSnapshot();
    if (view.composition) return false;
    const confirmed = presentation.getVisualSnapshot()?.view.confirmed;
    const start = position(event);
    if (!confirmed || !start) return false;
    cancel();
    const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = confirmed.frame;
    const frame = { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
    const scale = canvas.current.getBoundingClientRect().width / confirmed.displayList.width;
    const base = { pointerId: event.pointerId, element: event.currentTarget, frame, client: { x: event.clientX, y: event.clientY },
      start, scale, dragging: false };
    const selected = view.selection?.kind === 'object' && view.selection.slideId === slideId ? view.selection : null;
    const target = event.target as HTMLElement;
    const writable = !view.editState.readOnly;
    if (target.dataset?.pptxRotate !== undefined) {
      if (!selected || !writable) return true;
      const box = selectionFrame(selected);
      return begin(event, { ...base, kind: 'rotate', object: selected, rotation: selected.rotationDeg ?? 0,
        center: { x: box.x + box.width / 2, y: box.y + box.height / 2 } });
    }
    const which = target.dataset?.pptxEnd;
    if (which === 'start' || which === 'end') {
      if (!selected || !writable) return true;
      return begin(event, { ...base, kind: 'end', object: selected, which, ends: lineEnds(selected) });
    }
    if (target.dataset?.pptxResize) return false;
    const hit = hitConfirmedGeometry(store, start, scale);
    const payload = { frame, inputTime: event.timeStamp, undoGroup: 'selection' };
    if ((event.shiftKey || event.ctrlKey || event.metaKey) && (hit?.kind === 'shape' || hit?.kind === 'text' && selected)) {
      event.preventDefault();
      event.currentTarget.focus();
      void store.dispatch({ kind: 'selectObject', payload: { ...payload, x: start.x, y: start.y, scale, mode: 'toggle' } }).catch(() => {});
      return true;
    }
    if (selected?.members && hit && selected.members.some(({ bounds }) => start.x >= bounds.x && start.y >= bounds.y &&
      start.x <= bounds.x + bounds.width && start.y <= bounds.y + bounds.height)) {
      return begin(event, { ...base, kind: 'members', object: selected, delta: { x: 0, y: 0 } });
    }
    if (hit) return false;
    if (start.x < 0 || start.y < 0 || start.x > confirmed.displayList.width || start.y > confirmed.displayList.height) return false;
    const additive = event.shiftKey || event.ctrlKey || event.metaKey;
    if (!additive) {
      void store.dispatch({ kind: 'setSelection', payload: { selection: null, inputTime: event.timeStamp,
        undoGroup: 'selection' } }).catch(() => {});
    }
    return begin(event, { ...base, kind: 'marquee', additive, area: { x: start.x, y: start.y, width: 0, height: 0 } });
  }, [store, presentation, canvas, position, cancel]);

  const onPointerMove = useCallback((event: PointerEvent<HTMLElement>): boolean => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return false;
    const point = position(event);
    if (!point) return true;
    if (!current.dragging && passedDragThreshold(current.client.x, current.client.y, event.clientX, event.clientY, 4)) {
      current.dragging = true;
      if (current.kind === 'marquee') hold(current);
    }
    if (!current.dragging) return true;
    switch (current.kind) {
      case 'rotate':
        current.rotation = handleRotation(current.center, point, event.shiftKey);
        setPreview({ rotation: current.rotation });
        break;
      case 'end': {
        const fixed = current.which === 'start' ? current.ends[1] : current.ends[0];
        const moved = event.shiftKey ? snapLine(fixed, point) : point;
        current.ends = current.which === 'start' ? [moved, fixed] : [fixed, moved];
        setPreview({ line: { start: current.ends[0], end: current.ends[1] } });
        break;
      }
      case 'members':
        current.delta = { x: point.x - current.start.x, y: point.y - current.start.y };
        setPreview({ delta: current.delta });
        break;
      case 'marquee':
        current.area = { x: Math.min(current.start.x, point.x), y: Math.min(current.start.y, point.y),
          width: Math.abs(point.x - current.start.x), height: Math.abs(point.y - current.start.y) };
        setPreview({ marquee: current.area });
        break;
    }
    return true;
  }, [position, setPreview]);

  const onPointerUp = useCallback((event: PointerEvent<HTMLElement>): boolean => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return false;
    cancel();
    if (!store || !presentation?.current) return true;
    const view = store.getSnapshot();
    const commit = (entries: ShapeTransformEntry[]) => {
      if (view.editState.readOnly || !entries.length) return;
      void invokePeerless(presentation, { method: 'setShapeTransforms', args: [current.frame.slideId, entries] }).catch(() => {});
    };
    const payload = { frame: current.frame, inputTime: event.timeStamp, undoGroup: 'selection' };
    switch (current.kind) {
      case 'rotate':
        if (current.dragging && current.rotation !== (current.object.rotationDeg ?? 0)) {
          commit([rotationEntry(current.object, current.rotation)]);
        }
        break;
      case 'end': {
        if (!current.dragging) break;
        const entry = lineEntry(current.object, current.ends);
        if (entry) commit([entry]);
        break;
      }
      case 'members': {
        const moves = current.dragging ? memberMoves(current.object, current.delta) : [];
        if (!moves.length) {
          void store.dispatch({ kind: 'selectObject', payload: { ...payload, x: current.start.x, y: current.start.y,
            scale: current.scale } }).catch(() => {});
          break;
        }
        commit(moves);
        break;
      }
      case 'marquee':
        if (current.dragging && current.area.width > 0 && current.area.height > 0) {
          void store.dispatch({ kind: 'selectObject', payload: { ...payload, marquee: current.area,
            mode: current.additive ? 'add' : 'replace' } }).catch(() => {});
        }
        break;
    }
    return true;
  }, [store, presentation, cancel]);

  const onPointerCancel = useCallback((event: PointerEvent<HTMLElement>): boolean => {
    if (gesture.current?.pointerId !== event.pointerId) return false;
    cancel();
    return true;
  }, [cancel]);

  return { preview: preview.current, onPointerDown, onPointerMove, onPointerUp, onPointerCancel, cancel,
    active: () => gesture.current !== null };
}
