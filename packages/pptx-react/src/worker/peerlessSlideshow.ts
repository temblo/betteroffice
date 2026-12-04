import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { clickSteps, paragraphGroups, slideTimeline } from '../slideshow/timeline';
import type { PptxSlideshowSnapshot } from '../slideshow/controller';
import { createSlideshowSession, paintSlideAtStep, type SlideshowSession } from '../slideshow/session';
import { peerlessFrameSource } from './peerlessFrameSource';
import { loadPeerlessSlideMotion } from './peerlessMotion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/**
 * The editor's slideshow, for a presenter view a host draws: its place, stepping, and painting
 * into canvases of any same-origin window. The Present button's slideshow is the same one.
 * @experimental
 */
export interface PptxSlideshow {
  subscribe(listener: () => void): () => void;
  getSnapshot(): PptxSlideshowSnapshot;
  /**
   * Starts a show at `slideId`, the active slide by default, at click step `step`; it plays every
   * slide not hidden, and the one it starts from. Rejects with `invalid-arguments` for a slide that
   * is not in the deck.
   */
  start(options?: { slideId?: string; step?: number }): void;
  stop(): void;
  /** Plays the next click step, or moves to the next slide with its transition. */
  next(): void;
  /** Shows the previous click step's end, or the previous slide at its last step. */
  previous(): void;
  /** Shows a slide of the show at the end of click step `step`, without its transition. */
  goTo(slideId: string, step?: number): void;
  /**
   * Plays the show into `canvas`, transitions and effects included, fitted in `box` CSS pixels at
   * the pixel ratio of the canvas's window, until the returned function is called. Call `repaint`
   * after `box` changes.
   */
  attach(canvas: HTMLCanvasElement, box: () => { width: number; height: number }): () => void;
  repaint(): void;
  /** Paints a slide as it is at the end of click step `step` into `canvas`, `cssWidth` CSS pixels wide. */
  paintSlide(slideId: string, step: number, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  /** How many click steps a slide has. */
  steps(slideId: string): Promise<number>;
}

interface PeerlessShow {
  session: SlideshowSession;
  /** The deck positions a show plays. */
  shown(): number[];
  setStart(slideId: string | null): void;
  setErrors(handler: ((error: unknown) => void) | null): void;
}

const shows = new WeakMap<PeerlessPresentation, PeerlessShow>();

/** The deck positions a slideshow shows: every slide not hidden, and the one it starts from. */
function order(slides: readonly { id: string; hidden?: boolean }[], startId: string | null | undefined): number[] {
  return slides.flatMap((slide, index) => !slide.hidden || slide.id === startId ? [index] : []);
}

function revisionOf(run: PeerlessPresentation, id: string): string {
  const summary = run.client.state.slides.find((slide) => slide.id === id);
  const view = run.store.getSnapshot();
  const frame = id === view.confirmed?.frame.slideId ? view.confirmed : view.thumbnails.get(id);
  return `${id}:${frame?.frame.slideRevision ?? 'stale'}:${summary?.animations ?? 0}:${JSON.stringify(summary?.transition ?? null)}`;
}

/** @internal The editor's slideshow session, shared by the Present overlay and `api.slideshow`. */
export function peerlessShow(run: PeerlessPresentation): PeerlessShow {
  const known = shows.get(run);
  if (known) return known;
  let startId: string | null = null;
  let errors: ((error: unknown) => void) | null = null;
  const shown = () => order(run.client.state.slides, startId ?? run.client.state.activeSlideId);
  const slideAt = (index: number) => run.client.state.slides[shown()[index] ?? -1];
  const session = createSlideshowSession({
    slides: () => shown().map((position) => {
      const slide = run.client.state.slides[position]!;
      return { id: slide.id, transition: slide.transition ?? null, animated: (slide.animations ?? 0) > 0 };
    }),
    frame: (index) => peerlessFrameSource(run, shown()[index] ?? index),
    motion: (index) => {
      const slide = slideAt(index);
      return slide ? loadPeerlessSlideMotion(run, slide.id) : Promise.resolve({});
    },
    revision: (index) => {
      const slide = slideAt(index);
      return slide ? revisionOf(run, slide.id) : null;
    },
    fontCoverage: run.fontCoverage,
    onError: (error) => errors?.(error),
  });
  const show: PeerlessShow = {
    session,
    shown,
    setStart(slideId) { startId = slideId; },
    setErrors(handler) { errors = handler; },
  };
  shows.set(run, show);
  return show;
}

/** @internal The host API over the editor's slideshow. */
export function peerlessSlideshowApi(run: PeerlessPresentation): PptxSlideshow {
  const show = peerlessShow(run);
  const controller = show.session.controller;
  const deckIndex = (slideId: unknown) => {
    if (typeof slideId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
    const index = run.client.state.slides.findIndex((slide) => slide.id === slideId);
    if (index < 0) throw new PptxCommandAdmissionError('target-changed');
    return index;
  };
  const step = (value: unknown) => {
    if (value !== undefined && !(Number.isSafeInteger(value) && (value as number) >= 0)) {
      throw new PptxCommandAdmissionError('invalid-arguments');
    }
    return (value as number | undefined) ?? 0;
  };
  return {
    subscribe: (listener) => controller.subscribe(listener),
    getSnapshot: () => controller.getSnapshot(),
    start(options) {
      run.require();
      const slideId = options?.slideId ?? run.client.state.activeSlideId;
      const at = step(options?.step);
      if (slideId === null) throw new PptxCommandAdmissionError('target-changed');
      const position = deckIndex(slideId);
      show.setStart(slideId);
      controller.start(Math.max(0, show.shown().indexOf(position)), at);
    },
    stop() { controller.stop(); },
    next() { controller.next(); },
    previous() { controller.previous(); },
    goTo(slideId, at) {
      run.require();
      const index = show.shown().indexOf(deckIndex(slideId));
      if (index < 0) throw new PptxCommandAdmissionError('target-changed');
      controller.goTo(index, step(at));
    },
    attach(canvas, box) {
      run.require();
      if (!canvas || typeof canvas.getContext !== 'function' || typeof box !== 'function') {
        throw new PptxCommandAdmissionError('invalid-arguments');
      }
      return show.session.attach(canvas, box);
    },
    repaint() { show.session.repaint(); },
    async paintSlide(slideId, at, canvas, cssWidth) {
      run.require();
      const index = deckIndex(slideId);
      if (!canvas || typeof canvas.getContext !== 'function' || !Number.isFinite(cssWidth) || cssWidth <= 0) {
        throw new PptxCommandAdmissionError('invalid-arguments');
      }
      const motion = await loadPeerlessSlideMotion(run, slideId as string);
      const lease = await peerlessFrameSource(run, index);
      try { await paintSlideAtStep(lease, motion, step(at), canvas, cssWidth, run.fontCoverage); }
      finally { lease.release(); }
      run.require();
    },
    async steps(slideId) {
      run.require();
      const index = deckIndex(slideId);
      const motion = await loadPeerlessSlideMotion(run, slideId as string);
      const lease = await peerlessFrameSource(run, index);
      try { return clickSteps(slideTimeline(motion, (shapeId) => paragraphGroups(lease.frame, shapeId))); }
      finally { lease.release(); }
    },
  };
}
