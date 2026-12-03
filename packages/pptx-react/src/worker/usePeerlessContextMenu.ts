import { useCallback, useEffect, useRef, type PointerEvent as ReactPointerEvent, type RefObject } from 'react';
import { indexGeometry } from '@betteroffice/pptx/worker';
import { useContextMenu } from '../../../../shared/react-toolbar/ContextMenu';
import type { OverflowMenuEntry } from '../../../../shared/react-toolbar/MenuList';
import type { PptxCommandStore } from '../commands/types';
import { pptxCommandController } from '../commands/createPptxCommandStore';
import { pptxContextMenuEntries, type PptxContextMenuTarget } from '../contextMenu/menus';
import { useMenuTranslation } from '../i18n/useMenuTranslation';
import type { PptxContextMenuEvent } from '../PptxEditor';
import { hitConfirmedGeometry, peerlessKnownState } from './peerlessViewStore';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const LONG_PRESS_MS = 500;
const LONG_PRESS_SLOP_PX = 4;
const LONG_PRESS_MENU_WINDOW_MS = 1000;

function disable(entries: readonly OverflowMenuEntry[]): OverflowMenuEntry[] {
  return entries.map((entry) => entry.kind === 'item' ? { ...entry, disabled: true }
    : entry.kind === 'submenu' ? { ...entry, disabled: true, entries: disable(entry.entries) }
      : entry.kind === 'group' ? { ...entry, entries: disable(entry.entries) } : entry);
}

/** @internal How a host replaces the built-in menus. */
export interface PeerlessHostMenus {
  /** Read when a menu is asked for; undefined keeps the built-in menus. */
  onContextMenu(): ((event: PptxContextMenuEvent) => void) | undefined;
  /** Ends the stage's gesture for a touch that became a long press. */
  cancelPress(pointerId: number): void;
}

interface TouchPress {
  pointerId: number;
  x: number;
  y: number;
  target: EventTarget | null;
  timer?: ReturnType<typeof setTimeout>;
}

/** @internal */
export function usePeerlessContextMenu(run: PeerlessPresentation | null, commands: PptxCommandStore,
  surface: RefObject<HTMLDivElement | null>, canvas: RefObject<HTMLCanvasElement | null>, reviewing: boolean,
  focus: () => void, host?: PeerlessHostMenus) {
  const { t } = useMenuTranslation();
  const hostRef = useRef(host);
  hostRef.current = host;
  const pointerType = useRef<'mouse' | 'pen' | 'touch'>('mouse');
  const press = useRef<TouchPress | null>(null);
  const longPressed = useRef(-Infinity);
  const subscribe = useCallback((listener: () => void) => {
    const releases = [commands.subscribe(listener), run?.store.subscribePresentation(listener)];
    return () => { for (const release of releases) release?.(); };
  }, [commands, run]);
  const menu = useContextMenu({
    surface,
    subscribe,
    keyboardPoint() {
      const view = run?.store.getSnapshot();
      const bounds = canvas.current?.getBoundingClientRect();
      const frame = view?.confirmed;
      if (!view || !bounds || !frame) return null;
      const rect = view.selection?.kind === 'object' ? view.selection.bounds
        : view.selectionRects[0] ?? view.caret;
      if (!rect) return null;
      return { x: bounds.left + rect.x * bounds.width / frame.displayList.width,
        y: bounds.top + (rect.y + rect.height) * bounds.height / frame.displayList.height };
    },
    resolve(request) {
      if (!run?.current || !run.selectionEnabled || reviewing ||
        request.target instanceof Element && request.target.closest('[role="menu"]')) return null;
      const notify = hostRef.current?.onContextMenu();
      const view = run.store.getSnapshot();
      pptxCommandController(commands)?.refresh();
      const frame = view.confirmed;
      const bounds = canvas.current?.getBoundingClientRect();
      if (!frame || !bounds?.width || !bounds.height || view.composition) return null;
      let slideId = frame.frame.slideId;
      let shapeId = '';
      let target: PptxContextMenuTarget;
      let ready = () => true;
      let selecting: Promise<unknown> | null = null;
      if (request.modality === 'pointer') {
        const point = { x: (request.x - bounds.left) * frame.displayList.width / bounds.width,
          y: (request.y - bounds.top) * frame.displayList.height / bounds.height };
        const inside = point.x >= 0 && point.y >= 0 && point.x <= frame.displayList.width && point.y <= frame.displayList.height;
        if (!inside && !notify) return null;
        const hit = inside ? hitConfirmedGeometry(run.store, point, bounds.width / frame.displayList.width) : null;
        if (!hit && !notify) return null;
        const selected = view.selection;
        if (!hit) {
          target = 'empty';
          if (inside && selected) {
            selecting = run.store.dispatch({ kind: 'setSelection', payload: { selection: null,
              inputTime: performance.now(), undoGroup: 'selection' } });
          }
        } else if (hit.kind === 'text') {
          shapeId = hit.shapeId;
          target = indexGeometry(frame.displayList).hits.some(({ primitive, clips }) =>
            primitive.shapeId === hit.shapeId && primitive.kind === 'textBox' && primitive.storyId === hit.storyId &&
            clips.some((clip) => clip.kind === 'table')) ? 'table' : 'text';
          const same = selected && selected.kind !== 'object' && selected.kind !== 'shape' &&
            selected.slideId === frame.frame.slideId && selected.shapeId === hit.shapeId && selected.storyId === hit.storyId &&
            hit.position >= Math.min(selected.anchor, selected.focus) && hit.position <= Math.max(selected.anchor, selected.focus);
          if (!same) {
            ready = () => {
              const next = run.store.getSnapshot().selection;
              return Boolean(next && next.kind !== 'object' && next.slideId === frame.frame.slideId &&
                next.shapeId === hit.shapeId && next.storyId === hit.storyId && next.anchor === hit.position && next.focus === hit.position);
            };
            selecting = run.store.dispatch({ kind: 'selectAtPoint', payload: { frame: frame.frame, ...point, extend: false,
              inputTime: performance.now(), undoGroup: 'selection' } });
          }
        } else {
          shapeId = hit.shapeId;
          target = 'shape';
          ready = () => {
            const next = run.store.getSnapshot().selection;
            return next?.kind === 'object' && next.slideId === frame.frame.slideId && next.shapeId === hit.shapeId;
          };
          if (!ready()) selecting = run.store.dispatch({ kind: 'selectObject', payload: { frame: frame.frame, shapeId: hit.shapeId,
            inputTime: performance.now(), undoGroup: 'selection' } });
        }
      } else if (!view.selection) {
        if (!notify) return null;
        target = 'empty';
      } else {
        ({ slideId, shapeId } = view.selection);
        target = view.selection.kind === 'object' || view.selection.kind === 'shape' ? 'shape'
          : view.editState.toolbar.table ? 'table' : 'text';
      }
      const settled = selecting?.catch(() => {});
      if (notify) {
        const event: PptxContextMenuEvent = { clientX: request.x, clientY: request.y,
          pointerType: request.modality === 'keyboard' ? 'keyboard' : pointerType.current,
          target: target === 'empty' ? { kind: 'empty', slideId }
            : target === 'shape' ? { kind: 'shape', slideId, shapeIds: [shapeId] }
              : { kind: target === 'table' ? 'table' : 'text', slideId, shapeId } };
        if (!settled) notify(event);
        else void settled.then(() => {
          const latest = hostRef.current?.onContextMenu();
          if (run.current && latest) latest(event);
        });
        return true;
      }
      return { label: t(target === 'table' ? 'contextMenu.table' : target === 'shape' ? 'contextMenu.shape' : 'contextMenu.text'),
        returnFocus: focus,
        entries: () => {
          const entries = pptxContextMenuEntries(target, commands, t);
          return ready() && peerlessKnownState(run.store) ? entries : disable(entries);
        } };
    },
  });
  const open = menu.open;
  const endPress = useCallback((pointerId?: number) => {
    const current = press.current;
    if (!current || pointerId !== undefined && pointerId !== current.pointerId) return;
    clearTimeout(current.timer);
    press.current = null;
  }, []);
  const firePress = useCallback((): boolean => {
    const current = press.current;
    if (!current) return false;
    endPress();
    pointerType.current = 'touch';
    if (!open({ x: current.x, y: current.y, modality: 'pointer', target: current.target })) return false;
    longPressed.current = performance.now();
    hostRef.current?.cancelPress(current.pointerId);
    return true;
  }, [endPress, open]);
  const startPress = useCallback((event: ReactPointerEvent<HTMLElement>) => {
    endPress();
    if (event.pointerType !== 'touch' || !event.isPrimary || !hostRef.current?.onContextMenu() || reviewing ||
      !run?.current || !run.selectionEnabled || run.store.getSnapshot().composition) return;
    const current: TouchPress = { pointerId: event.pointerId, x: event.clientX, y: event.clientY, target: event.target };
    current.timer = setTimeout(() => { if (press.current === current) firePress(); }, LONG_PRESS_MS);
    press.current = current;
  }, [endPress, firePress, reviewing, run]);
  const movePress = useCallback((event: ReactPointerEvent<HTMLElement>) => {
    const current = press.current;
    if (current?.pointerId === event.pointerId &&
      Math.hypot(event.clientX - current.x, event.clientY - current.y) > LONG_PRESS_SLOP_PX) endPress();
  }, [endPress]);
  useEffect(() => {
    const element = surface.current;
    if (!element) return;
    const pointerDown = (event: PointerEvent) => {
      if (event.pointerType === 'mouse' || event.pointerType === 'pen' || event.pointerType === 'touch') {
        pointerType.current = event.pointerType;
      }
    };
    const contextMenu = (event: MouseEvent) => {
      if (!hostRef.current?.onContextMenu()) return;
      if (press.current) {
        if (firePress()) event.preventDefault();
      } else if (performance.now() - longPressed.current < LONG_PRESS_MENU_WINDOW_MS) event.preventDefault();
    };
    element.addEventListener('pointerdown', pointerDown, true);
    element.addEventListener('contextmenu', contextMenu, true);
    return () => {
      element.removeEventListener('pointerdown', pointerDown, true);
      element.removeEventListener('contextmenu', contextMenu, true);
    };
  });
  useEffect(() => { menu.close(); endPress(); }, [run, reviewing, menu.close, endPress]);
  useEffect(() => () => endPress(), [endPress]);
  return { ...menu, press: { start: startPress, move: movePress, end: endPress } };
}
