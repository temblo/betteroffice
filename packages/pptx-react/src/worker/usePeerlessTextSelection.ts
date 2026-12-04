import { useCallback, useEffect, useLayoutEffect, useRef, type PointerEvent, type RefObject } from 'react';
import {
  commandMotion, navigateConfirmedSelection, setPeerlessGestureActive, peerlessInputReference,
  peerlessKnownState, peerlessSelectionInTableCell, type PeerlessViewStore,
} from './peerlessViewStore';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import { peerlessPositionAtPoint } from './createPeerlessEditorApi';
import { peerlessCellAt, peerlessCellOfStory, peerlessTableCells, peerlessTextBox, type PeerlessTableCell } from './peerlessTableCells';

let nextPointerGroup = 0;

type CellPoint = { row: number; column: number };
type CellSelection = { slideId: string; shapeId: string; anchor: CellPoint; focus: CellPoint };

/** The text length of a laid-out story: its runs, and one break between paragraphs. */
function storyLength(paragraphs: readonly { runs: readonly { text: string }[] }[]): number {
  return paragraphs.reduce((length, paragraph) => length + paragraph.runs.reduce((sum, run) => sum + run.text.length, 0), 0) +
    Math.max(paragraphs.length - 1, 0);
}

/** The cell next to `cell` in `motion`'s direction, past its span; `null` at the table's edge. */
function neighbour(cell: PeerlessTableCell, motion: 'left' | 'right' | 'up' | 'down', rows: number, columns: number): CellPoint | null {
  switch (motion) {
    case 'left': return cell.column > 0 ? { row: cell.row, column: cell.column - 1 } : null;
    case 'right': return cell.column + cell.columnSpan < columns ? { row: cell.row, column: cell.column + cell.columnSpan } : null;
    case 'up': return cell.row > 0 ? { row: cell.row - 1, column: cell.column } : null;
    default: return cell.row + cell.rowSpan < rows ? { row: cell.row + cell.rowSpan, column: cell.column } : null;
  }
}

export function usePeerlessTextSelection(store: PeerlessViewStore | null, {
  canvas, presentation, focus,
}: { canvas?: RefObject<HTMLCanvasElement | null>; presentation?: PeerlessPresentation | null;
  focus?: () => void } = {}) {
  const gesture = useRef<{ pointerId: number; group: string; element: HTMLElement;
    granularity: 'character' | 'word' | 'paragraph'; x: number; y: number;
    lastX: number; lastY: number; dragging: boolean; inFlight?: boolean;
    queued?: PointerEvent<HTMLElement>;
    /** The table cell the press began in, and whether the drag has left it for other cells. */
    cell?: { slideId: string; shapeId: string; start: CellPoint; focus?: string } } | null>(null);
  const cells = useRef<CellSelection | null>(null);
  const selectCells = useCallback((selection: CellSelection, inputTime: number) => {
    if (!store) return;
    cells.current = selection;
    void store.dispatch({ kind: 'selectTableCells', payload: { ...selection, inputTime, undoGroup: 'selection' } }).catch(() => {});
  }, [store]);
  const recent = useRef<{ time: number; x: number; y: number; target: string; count: number } | null>(null);
  useLayoutEffect(() => () => {
    const current = gesture.current;
    if (store) setPeerlessGestureActive(store, 'text', false);
    gesture.current = null;
    if (current) current.element.releasePointerCapture?.(current.pointerId);
    recent.current = null;
  }, [store]);

  const move = useCallback((event: KeyboardEvent): boolean => {
    if (!store) return false;
    const motion = commandMotion(event.key, event);
    if (!motion) return false;
    if (event.shiftKey && (motion === 'left' || motion === 'right' || motion === 'up' || motion === 'down') &&
      extendCells(motion, event.timeStamp)) {
      event.preventDefault();
      return true;
    }
    const cell = motion === 'nextCell' || motion === 'previousCell';
    if (!cell && store.getSnapshot().selection?.kind === 'object') return false;
    if (cell && !peerlessSelectionInTableCell(store)) return false;
    const extend = event.shiftKey && !cell;
    const textDependent = motion === 'wordLeft' || motion === 'wordRight' ||
      motion === 'storyStart' || motion === 'storyEnd';
    if (!textDependent && peerlessKnownState(store)) {
      const selection = navigateConfirmedSelection(store, event.key, extend, event);
      if (!selection) return false;
      event.preventDefault();
      void store.dispatch({ kind: 'setSelection', payload: { selection,
        inputTime: event.timeStamp, undoGroup: 'selection' } }).catch(() => {});
      return true;
    }
    const at = peerlessInputReference(store, true);
    if (!at) return false;
    event.preventDefault();
    void store.dispatch({ kind: 'moveSelection', payload: { at, motion, extend,
      inputTime: event.timeStamp, undoGroup: 'selection' } }).catch(() => {});
    return true;
  }, [store]);

  /** Shift with an arrow past a cell's text, or with cells selected, selects table cells. */
  function extendCells(motion: 'left' | 'right' | 'up' | 'down', inputTime: number): boolean {
    if (!store) return false;
    const view = store.getSnapshot();
    const selected = view.selection;
    const primitives = view.confirmed?.displayList.primitives;
    if (!selected || selected.kind === 'object' || selected.kind === 'shape' || !primitives || !peerlessKnownState(store)) return false;
    const located = peerlessCellOfStory(primitives, selected.storyId);
    if (!located) return false;
    const { table, cell } = located;
    const state = view.editState.toolbar.table;
    const current = cells.current && state?.cells && cells.current.shapeId === table.shapeId &&
      cells.current.slideId === selected.slideId ? cells.current : null;
    if (current) {
      const focus = table.cells.find((entry) => entry.row <= current.focus.row && current.focus.row < entry.row + entry.rowSpan &&
        entry.column <= current.focus.column && current.focus.column < entry.column + entry.columnSpan);
      const next = focus ? neighbour(focus, motion, table.rows, table.columns) : null;
      if (next) selectCells({ ...current, focus: next }, inputTime);
      return true;
    }
    const length = storyLength(peerlessTextBox(primitives, selected.storyId)?.paragraphs ?? []);
    const atEdge = motion === 'left' || motion === 'up' ? selected.focus <= 0 : selected.focus >= length;
    const next = atEdge ? neighbour(cell, motion, table.rows, table.columns) : null;
    if (!next) return false;
    selectCells({ slideId: selected.slideId, shapeId: table.shapeId, anchor: { row: cell.row, column: cell.column }, focus: next }, inputTime);
    return true;
  }

  const selectAll = useCallback((event: KeyboardEvent): boolean => {
    if (!store) return false;
    const pending = peerlessInputReference(store, true)?.source === 'afterSeq';
    if (!pending && store.getSnapshot().selection?.kind === 'object') return false;
    for (const [motion, extend] of [['storyStart', false], ['storyEnd', true]] as const) {
      const at = peerlessInputReference(store, true);
      if (!at) return false;
      void store.dispatch({ kind: 'moveSelection', payload: { at, motion, extend,
        inputTime: event.timeStamp, undoGroup: 'selection' } }, { reportRefusal: false }).catch(() => {});
    }
    return true;
  }, [store]);

  const select = useCallback(function select(event: PointerEvent<HTMLElement>, drag: boolean, final = false): boolean {
    if (!store || !presentation?.selectionEnabled || !canvas?.current || store.getSnapshot().composition) return false;
    const confirmed = presentation.getVisualSnapshot()?.view.confirmed;
    const bounds = canvas.current.getBoundingClientRect();
    if (!confirmed || !bounds.width || !bounds.height) return false;
    const x = (event.clientX - bounds.left) * confirmed.displayList.width / bounds.width;
    const y = (event.clientY - bounds.top) * confirmed.displayList.height / bounds.height;
    if (!drag && (x < 0 || y < 0 || x > confirmed.displayList.width || y > confirmed.displayList.height)) return false;
    const at = peerlessInputReference(store, true);
    let extend = drag;
    if (!drag) {
      const hit = peerlessPositionAtPoint(presentation, canvas.current, event.clientX, event.clientY);
      if (!hit) {
        recent.current = null;
        event.preventDefault();
        void store.dispatch({ kind: 'setSelection', payload: { selection: null,
          inputTime: event.timeStamp, undoGroup: 'selection' } }).catch(() => {});
        event.currentTarget.focus();
        return true;
      }
      if (hit.kind !== 'text') return false;
      const selected = at?.source === 'confirmed' ? at.selection : null;
      extend = event.shiftKey && (at?.source === 'afterSeq' || selected?.slideId === confirmed.frame.slideId &&
        selected.shapeId === hit.shapeId && selected.storyId === hit.storyId && selected.kind !== 'shape' && selected.kind !== 'object');
      const target = JSON.stringify([confirmed.frame.slideId, hit.shapeId, hit.storyId]);
      const previous = recent.current;
      const repeated = previous?.target === target && event.timeStamp - previous.time <= 600 &&
        Math.hypot(event.clientX - previous.x, event.clientY - previous.y) <= 6;
      const count = event.shiftKey ? 1 : event.detail > 0 ? Math.min(event.detail, 3)
        : repeated ? Math.min(previous!.count + 1, 3) : 1;
      recent.current = { target, count, time: event.timeStamp, x: event.clientX, y: event.clientY };
      const located = peerlessCellOfStory(confirmed.displayList.primitives, hit.storyId);
      cells.current = null;
      gesture.current = { pointerId: event.pointerId, group: `pointer-${++nextPointerGroup}`,
        granularity: count >= 3 ? 'paragraph' : count === 2 ? 'word' : 'character',
        element: event.currentTarget, x: event.clientX, y: event.clientY,
        lastX: event.clientX, lastY: event.clientY, dragging: false,
        ...(located ? { cell: { slideId: confirmed.frame.slideId, shapeId: located.table.shapeId,
          start: { row: located.cell.row, column: located.cell.column } } } : {}) };
      setPeerlessGestureActive(store, 'text', true);
      event.currentTarget.setPointerCapture?.(event.pointerId);
    }
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return false;
    event.preventDefault();
    if (drag && current.lastX === event.clientX && current.lastY === event.clientY) {
      current.queued = undefined;
      return true;
    }
    if (drag && current.inFlight && !final) {
      current.queued = event;
      return true;
    }
    current.queued = undefined;
    current.lastX = event.clientX;
    current.lastY = event.clientY;
    const start = current.cell;
    if (drag && start && start.slideId === confirmed.frame.slideId) {
      const table = peerlessTableCells(confirmed.displayList.primitives, start.shapeId);
      const over = table ? peerlessCellAt(table, x, y) : null;
      const covers = (cell: PeerlessTableCell, point: CellPoint) => cell.row <= point.row && point.row < cell.row + cell.rowSpan &&
        cell.column <= point.column && point.column < cell.column + cell.columnSpan;
      if (over && (start.focus || !covers(over, start.start))) {
        const key = `${over.row}:${over.column}`;
        if (key !== start.focus) {
          start.focus = key;
          selectCells({ slideId: start.slideId, shapeId: start.shapeId, anchor: start.start,
            focus: { row: over.row, column: over.column } }, event.timeStamp);
        }
        focus?.();
        return true;
      }
    }
    const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = confirmed.frame;
    if (drag) current.inFlight = true;
    const operation = store.dispatch({ kind: 'selectAtPoint', payload: {
      ...(at ? { at } : {}), frame: { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation },
      x, y, extend, granularity: current.granularity, drag,
      inputTime: event.timeStamp, undoGroup: current.group,
    } });
    const settled = () => {
      if (!drag || gesture.current !== current) return;
      current.inFlight = false;
      const queued = current.queued;
      current.queued = undefined;
      if (queued) select(queued, true);
    };
    void operation.then(settled, settled);
    focus?.();
    return true;
  }, [store, presentation, canvas, focus]);

  const flush = useCallback(() => {
    const queued = gesture.current?.queued;
    if (queued) select(queued, true, true);
  }, [select]);
  useEffect(() => {
    const stage = canvas?.current?.closest('[role="application"]');
    if (!stage) return;
    const events = ['keydown', 'beforeinput', 'paste', 'compositionstart'];
    for (const event of events) stage.addEventListener(event, flush, true);
    return () => { for (const event of events) stage.removeEventListener(event, flush, true); };
  }, [canvas, store, flush]);

  const onPointerDown = useCallback((event: PointerEvent<HTMLElement>) => {
    if (event.button !== 0 || event.isPrimary === false) return;
    flush();
    select(event, false);
  }, [select, flush]);
  const onPointerMove = useCallback((event: PointerEvent<HTMLElement>) => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return;
    if (!current.dragging && Math.hypot(event.clientX - current.x, event.clientY - current.y) <= 3) return;
    current.dragging = true;
    recent.current = null;
    select(event, true);
  }, [select]);
  const onPointerUp = useCallback((event: PointerEvent<HTMLElement>) => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return;
    if (current.dragging) select(event, true, true);
    gesture.current = null;
    if (store) setPeerlessGestureActive(store, 'text', false);
    current.element.releasePointerCapture?.(event.pointerId);
  }, [select, store]);
  const onPointerCancel = useCallback((event: PointerEvent<HTMLElement>) => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return;
    gesture.current = null;
    if (store) setPeerlessGestureActive(store, 'text', false);
    current.element.releasePointerCapture?.(event.pointerId);
    recent.current = null;
  }, [store]);
  return { move, selectAll, onPointerDown, onPointerMove, onPointerUp, onPointerCancel,
    onLostPointerCapture: onPointerCancel };
}
