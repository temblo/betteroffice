import type { AnimationSnapshot, PptxPresence, PptxPresencePeer, SlideDisplayList } from '@betteroffice/pptx';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { slideTitle } from './slideMirror';
import type { PeerlessConfirmedFrame, PeerlessViewSnapshot } from './peerlessViewStore';
import { peerlessPainterFactories, type PeerlessPresentation } from './usePeerlessPresentation';
import { peerlessSlideSelection, setPeerlessSlideSelection, subscribePeerlessSlideSelection } from './peerlessSlideSelection';
import { peerlessAnimationSelection, peerlessSlideMotion, setPeerlessAnimationSelection,
  subscribePeerlessMotion } from './peerlessMotion';
import { peerlessCommentSelection, peerlessComments, subscribePeerlessComments,
  type PptxViewCommentThread } from './peerlessComments';

/** @experimental */
export interface PptxViewSlide {
  id: string;
  index: number;
  /**
   * The text of the slide's title placeholder, as the built-in strip names it; empty without one.
   * In the master view, the master's or layout's name, or its title placeholder's text without one.
   */
  title: string;
  layoutPartPath: string | null;
  /** The slideshow skips it. */
  hidden: boolean;
  /** The section it is in; `null` in a deck without sections and for masters and layouts. */
  section: { id: string; name: string } | null;
  /** A slide, or in the master view a master or layout. */
  kind: 'slide' | 'master' | 'layout';
  /** Grows whenever the slide's thumbnail would paint differently, so a host repaints only changed slides. */
  revision: number;
}

/** @experimental A named run of slides. */
export interface PptxViewSection {
  id: string;
  name: string;
  slideIds: readonly string[];
}

/** @experimental `shapeIds` lists every selected shape, the leading one first. */
export type PptxViewSelection =
  | { kind: 'none' }
  | { kind: 'shapes'; slideId: string; shapeIds: readonly string[] }
  | { kind: 'text'; slideId: string; shapeId: string }
  /**
   * Text in a table: the caret's cell, and the cells selected by dragging across them or with Shift
   * and the arrows, grown to whole merges.
   */
  | { kind: 'table'; slideId: string; shapeId: string; row?: number; column?: number;
    cells?: { firstRow: number; firstColumn: number; lastRow: number; lastColumn: number } };

/** @experimental */
export interface PptxViewPeer {
  clientId: number;
  name: string;
  color: string;
  slideId: string | null;
  shapeId: string | null;
}

/** @experimental A frozen picture of the editor for host-drawn chrome. */
export interface PptxViewSnapshot {
  readOnly: boolean;
  slides: readonly PptxViewSlide[];
  activeSlideId: string | null;
  selection: PptxViewSelection;
  /** The active slide's speaker notes. */
  notes: string;
  /** Collaborators from `collaboration.presence`, empty without it. */
  peers: readonly PptxViewPeer[];
  /** The deck's sections in order, empty without any. */
  sections: readonly PptxViewSection[];
  /** `slides` lists the masters and layouts, each master followed by its layouts. */
  masterView: boolean;
  /** The slides the host selected with `selectSlides`, which the slide commands act on. */
  selectedSlideIds: readonly string[];
  /** The active slide's effects in play order, empty until they are read and in the master view. */
  animations: readonly AnimationSnapshot[];
  /** The effect the host selected with `selectAnimation`, which the animation commands act on. */
  selectedAnimationId: string | null;
  /** Every comment thread of the deck, in slide order and then as they were made, read again as anyone edits them. */
  comments: readonly PptxViewCommentThread[];
  /** The thread or reply selected with `selectComment` or a pin, which the comment commands act on. */
  selectedCommentId: string | null;
}

/**
 * The editor's state for `useSyncExternalStore`: `getSnapshot` returns the same object until
 * something in it changes. The active slide's `revision` follows its edits once they settle.
 * @experimental
 */
export interface PptxView {
  subscribe(listener: () => void): () => void;
  getSnapshot(): PptxViewSnapshot;
}

/** @internal */
export interface PeerlessHostView extends PptxView {
  setPresence(presence: PptxPresence | undefined): void;
  paintThumbnail(slideId: string, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  paintLayout(layoutPartPath: string, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  selectSlides(slideIds: readonly string[]): void;
  selectAnimation(animationId: string | null): void;
  dispose(): void;
}

const ACTIVE_SETTLE_MS = 400;
const NO_SELECTION: PptxViewSelection = Object.freeze({ kind: 'none' });
const titles = new WeakMap<SlideDisplayList, string | null>();

function titleOf(list: SlideDisplayList): string | null {
  if (!titles.has(list)) titles.set(list, slideTitle(list));
  return titles.get(list)!;
}

/** @internal A view that paints a frame alone, without selection or input. */
export function peerlessThumbnailView(frame: PeerlessConfirmedFrame): PeerlessViewSnapshot {
  return { confirmed: frame, selection: null, focused: false, caret: null,
    selectionRects: [], composition: null, echo: null, activeLine: null, activeContextBytes: 0,
    pending: [], waitingInputCount: 0, appliedThroughSeq: frame.frame.coversThroughSeq,
    presentedThroughSeq: frame.frame.coversThroughSeq,
    editState: { readOnly: true, canUndo: false, canRedo: false,
      toolbar: { target: null, storedMarks: {}, formatting: null, alignment: null,
        hyperlink: null, table: null, canEditText: false } },
    thumbnails: new Map(), dirtyThumbnailIds: new Set<string>() };
}

function sameSelection(a: PptxViewSelection, b: PptxViewSelection): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === 'none' || b.kind === 'none') return true;
  if (a.slideId !== b.slideId) return false;
  if (a.kind === 'shapes' && b.kind === 'shapes') {
    return a.shapeIds.length === b.shapeIds.length && a.shapeIds.every((id, index) => id === b.shapeIds[index]);
  }
  if (a.kind === 'table' && b.kind === 'table') {
    const range = (value: typeof a) => value.cells
      ? `${value.cells.firstRow},${value.cells.firstColumn},${value.cells.lastRow},${value.cells.lastColumn}` : '';
    if (a.row !== b.row || a.column !== b.column || range(a) !== range(b)) return false;
  }
  return 'shapeId' in a && 'shapeId' in b && a.shapeId === b.shapeId;
}

/** @internal */
export function createPeerlessHostView(run: PeerlessPresentation): PeerlessHostView {
  const listeners = new Set<() => void>();
  const records = new Map<string, { frame: PeerlessConfirmedFrame | null; revision: number; title: string | null }>();
  const tickets = new WeakMap<HTMLCanvasElement, object>();
  const painters = new WeakMap<HTMLCanvasElement, { dispose(): void }>();
  const fetches = new Map<string, Promise<boolean>>();
  let snapshot: PptxViewSnapshot | null = null;
  let seen: { view: PeerlessViewSnapshot; slides: unknown } | null = null;
  let stale = true;
  let queued = false;
  let disposed = false;
  let revisionCounter = 0;
  let peers: readonly PptxPresencePeer[] = [];
  let presence: PptxPresence | undefined;
  let offPresence = () => {};
  let settled: PeerlessConfirmedFrame | null = null;
  let latest: PeerlessConfirmedFrame | null = null;
  let settleTimer: ReturnType<typeof setTimeout> | undefined;

  const changed = () => {
    stale = true;
    if (queued || disposed || !listeners.size) return;
    queued = true;
    queueMicrotask(() => {
      queued = false;
      if (!disposed) for (const listener of [...listeners]) listener();
    });
  };
  const settle = () => {
    clearTimeout(settleTimer);
    settleTimer = undefined;
    settled = run.store.getSnapshot().confirmed;
    changed();
  };
  const presented = () => {
    const confirmed = run.store.getSnapshot().confirmed;
    if (confirmed !== latest) {
      latest = confirmed;
      if (confirmed && settled && confirmed.frame.slideId === settled.frame.slideId) {
        clearTimeout(settleTimer);
        settleTimer = setTimeout(settle, ACTIVE_SETTLE_MS);
      } else settle();
    }
    changed();
  };
  const releases = [run.store.subscribePresentation(presented), run.store.subscribeStructure(changed),
    run.store.subscribeEditState(changed), subscribePeerlessSlideSelection(run, changed), subscribePeerlessMotion(run, changed),
    subscribePeerlessComments(run, changed)];

  function revisionOf(id: string, frame: PeerlessConfirmedFrame | null | undefined, title: string | null): number {
    const record = records.get(id);
    if (!record) {
      const revision = frame ? ++revisionCounter : 0;
      records.set(id, { frame: frame ?? null, revision, title });
      return revision;
    }
    if (frame && frame !== record.frame) {
      record.frame = frame;
      record.revision = ++revisionCounter;
    }
    if (title !== null) record.title = title;
    return record.revision;
  }

  function compute(): PptxViewSnapshot {
    const view = run.store.getSnapshot();
    const confirmed = view.confirmed;
    if (confirmed && settled?.frame.slideId !== confirmed.frame.slideId) {
      clearTimeout(settleTimer);
      settleTimer = undefined;
      settled = latest = confirmed;
    }
    const activeSlideId = confirmed?.frame.slideId ?? null;
    const live = new Set<string>();
    const state = run.client.state;
    const masterView = state.masterView ?? false;
    const sectionNames = new Map((state.sections ?? []).map((section) => [section.id, section.name]));
    const kinds = new Map((state.masters ?? []).map((master) => [master.id, master.kind]));
    const names = new Map((state.masters ?? []).map((master) => [master.id, master.name]));
    const slides = state.slides.map((slide, index) => {
      live.add(slide.id);
      const active = slide.id === activeSlideId;
      const current = active ? confirmed : view.thumbnails.get(slide.id);
      const title = current ? titleOf(current.displayList) ?? '' : null;
      const revision = revisionOf(slide.id, active ? settled : current, title);
      const sectionName = slide.sectionId ? sectionNames.get(slide.sectionId) : undefined;
      const placeholder = title ?? records.get(slide.id)?.title;
      return { id: slide.id, index, title: (masterView ? names.get(slide.id) || placeholder : placeholder ?? slide.name) ?? '',
        layoutPartPath: slide.layoutPartPath, hidden: slide.hidden ?? false,
        section: slide.sectionId && sectionName !== undefined ? { id: slide.sectionId, name: sectionName } : null,
        kind: masterView ? kinds.get(slide.id) ?? 'layout' : 'slide', revision } satisfies PptxViewSlide;
    });
    const sections = (state.sections ?? []).map((section) => ({ id: section.id, name: section.name, slideIds: section.slideIds }));
    const selectedSlideIds = masterView ? [] : peerlessSlideSelection(run).filter((id) => live.has(id));
    for (const id of records.keys()) if (!live.has(id)) records.delete(id);
    const selected = view.selection;
    const table = view.editState.toolbar.table;
    const selection: PptxViewSelection = !selected ? NO_SELECTION
      : selected.kind === 'object' || selected.kind === 'shape'
        ? { kind: 'shapes', slideId: selected.slideId, shapeIds: selected.kind === 'object' && selected.members
          ? selected.members.map((member) => member.shapeId) : [selected.shapeId] }
        : table?.shapeId === selected.shapeId
          ? { kind: 'table', slideId: selected.slideId, shapeId: selected.shapeId, row: table.row, column: table.column,
            ...(table.cells && table.range ? { cells: { ...table.range } } : {}) }
          : { kind: 'text', slideId: selected.slideId, shapeId: selected.shapeId };
    const notes = view.editState.notes?.slideId === activeSlideId ? view.editState.notes?.text ?? '' : '';
    const nextPeers = peers.map((peer) => ({ clientId: peer.state.clientId, name: peer.state.user.name,
      color: peer.state.user.color, slideId: peer.state.cursor?.slideId ?? null, shapeId: peer.state.cursor?.shapeId ?? null }));
    const previous = snapshot;
    const sameSlides = previous !== null && previous.slides.length === slides.length && slides.every((slide, index) => {
      const other = previous.slides[index]!;
      return slide.id === other.id && slide.index === other.index && slide.title === other.title &&
        slide.layoutPartPath === other.layoutPartPath && slide.hidden === other.hidden && slide.revision === other.revision &&
        slide.kind === other.kind && slide.section?.id === other.section?.id && slide.section?.name === other.section?.name;
    });
    const sameSections = previous !== null && JSON.stringify(previous.sections) === JSON.stringify(sections);
    const sameSelected = previous !== null && previous.selectedSlideIds.length === selectedSlideIds.length &&
      selectedSlideIds.every((id, index) => previous.selectedSlideIds[index] === id);
    const samePeers = previous !== null && previous.peers.length === nextPeers.length && nextPeers.every((peer, index) => {
      const other = previous.peers[index]!;
      return peer.clientId === other.clientId && peer.name === other.name && peer.color === other.color &&
        peer.slideId === other.slideId && peer.shapeId === other.shapeId;
    });
    const readOnly = view.editState.readOnly;
    const animations = activeSlideId && !masterView ? peerlessSlideMotion(run, activeSlideId)?.animations ?? [] : [];
    const sameAnimations = previous !== null && JSON.stringify(previous.animations) === JSON.stringify(animations);
    const selectedAnimationId = animations.some((effect) => effect.id === peerlessAnimationSelection(run))
      ? peerlessAnimationSelection(run) : null;
    const comments = peerlessComments(run);
    const chosen = peerlessCommentSelection(run);
    const selectedCommentId = chosen && comments.some((thread) => thread.id === chosen ||
      thread.replies.some((reply) => reply.id === chosen)) ? chosen : null;
    if (previous && sameSlides && samePeers && sameSections && sameSelected && previous.masterView === masterView &&
      previous.readOnly === readOnly && previous.activeSlideId === activeSlideId &&
      previous.notes === notes && sameSelection(previous.selection, selection) && sameAnimations &&
      previous.selectedAnimationId === selectedAnimationId && previous.comments === comments &&
      previous.selectedCommentId === selectedCommentId) return previous;
    return Object.freeze({
      readOnly,
      slides: sameSlides ? previous!.slides : Object.freeze(slides.map((slide) =>
        Object.freeze({ ...slide, section: slide.section && Object.freeze(slide.section) }))),
      sections: sameSections ? previous!.sections : Object.freeze(sections.map((section) =>
        Object.freeze({ ...section, slideIds: Object.freeze([...section.slideIds]) }))),
      masterView,
      selectedSlideIds: sameSelected ? previous!.selectedSlideIds : Object.freeze(selectedSlideIds),
      activeSlideId,
      selection: previous && sameSelection(previous.selection, selection) ? previous.selection
        : Object.freeze(selection.kind === 'shapes' ? { ...selection, shapeIds: Object.freeze([...selection.shapeIds]) } : selection),
      notes,
      peers: samePeers ? previous!.peers : Object.freeze(nextPeers.map((peer) => Object.freeze(peer))),
      animations: sameAnimations ? previous!.animations : Object.freeze(animations.map((effect) => Object.freeze({ ...effect }))),
      selectedAnimationId,
      comments,
      selectedCommentId,
    });
  }

  function fetchThumbnail(slideId: string): Promise<boolean> {
    const pending = fetches.get(slideId);
    if (pending) return pending;
    const request = run.client.thumbnail(slideId).then((reply) => {
      run.require();
      if (reply.status === 'refused') return false;
      if (reply.status === 'frame') run.store.installThumbnail(reply.frame);
      return true;
    }, (error: unknown) => {
      if (!run.client.state.slides.some((slide) => slide.id === slideId)) return false;
      throw error;
    }).finally(() => { fetches.delete(slideId); });
    fetches.set(slideId, request);
    return request;
  }

  async function thumbnailFrame(slideId: string): Promise<PeerlessConfirmedFrame | null> {
    for (let attempt = 0; attempt < 3; attempt++) {
      run.require();
      if (!run.client.state.slides.some((slide) => slide.id === slideId)) return null;
      const view = run.store.getSnapshot();
      if (view.confirmed?.frame.slideId === slideId) return view.confirmed;
      const cached = view.thumbnails.get(slideId);
      if (cached) return cached;
      if (!await fetchThumbnail(slideId)) return null;
    }
    return null;
  }

  async function paint(slideId: string, canvas: HTMLCanvasElement, cssWidth: number,
    read: () => Promise<PeerlessConfirmedFrame | null>): Promise<void> {
    run.require();
    if (typeof slideId !== 'string' || !canvas || typeof canvas.getContext !== 'function' ||
      !Number.isFinite(cssWidth) || cssWidth <= 0) throw new PptxCommandAdmissionError('invalid-arguments');
    const ticket = {};
    tickets.set(canvas, ticket);
    painters.get(canvas)?.dispose();
    painters.delete(canvas);
    const frame = await read();
    run.require();
    if (!frame || tickets.get(canvas) !== ticket) return;
    const painter = peerlessPainterFactories.frame(canvas, {
      scale: cssWidth / frame.displayList.width,
      dpr: canvas.ownerDocument.defaultView?.devicePixelRatio ?? 1,
      images: run.thumbnailImages ?? run.images,
      fontCoverage: run.fontCoverage?.thumbnails,
      current: () => !disposed && run.current && tickets.get(canvas) === ticket,
    });
    painters.set(canvas, painter);
    try {
      painter.paintFrame(frame, peerlessThumbnailView(frame));
      await painter.whenPainted();
    } finally {
      painter.dispose();
      if (painters.get(canvas) === painter) painters.delete(canvas);
    }
    run.require();
  }

  return {
    subscribe(listener) {
      if (disposed) return () => {};
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    getSnapshot() {
      const view = run.store.getSnapshot();
      const slides = run.client.state.slides;
      if (stale || !snapshot || seen?.view !== view || seen.slides !== slides) {
        snapshot = compute();
        seen = { view, slides };
        stale = false;
      }
      return snapshot;
    },
    setPresence(next) {
      if (disposed || next === presence) return;
      offPresence();
      presence = next;
      peers = next?.peers ?? [];
      offPresence = next?.onPresence((value) => { peers = value; changed(); }) ?? (() => {});
      changed();
    },
    selectSlides(slideIds) {
      run.require();
      if (!Array.isArray(slideIds) || slideIds.some((id) => typeof id !== 'string') || new Set(slideIds).size !== slideIds.length) {
        throw new PptxCommandAdmissionError('invalid-arguments');
      }
      setPeerlessSlideSelection(run, slideIds);
    },
    selectAnimation(animationId) {
      run.require();
      if (animationId !== null && typeof animationId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      setPeerlessAnimationSelection(run, animationId);
    },
    async paintLayout(layoutPartPath, canvas, cssWidth) {
      run.require();
      const entry = run.client.state.masters?.find((master) => master.partPath === layoutPartPath);
      if (typeof layoutPartPath !== 'string' || !entry) throw new PptxCommandAdmissionError('invalid-arguments');
      if (run.client.state.masterView) return paint(entry.id, canvas, cssWidth, () => thumbnailFrame(entry.id));
      return paint(entry.id, canvas, cssWidth, async () => {
        const reply = await run.client.thumbnail(entry.id);
        run.require();
        return reply.status === 'frame' ? run.store.decodePreview(reply.frame) : null;
      });
    },
    async paintThumbnail(slideId, canvas, cssWidth) {
      return paint(slideId, canvas, cssWidth, () => thumbnailFrame(slideId));
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      clearTimeout(settleTimer);
      offPresence();
      for (const release of releases) release();
      listeners.clear();
    },
  };
}
