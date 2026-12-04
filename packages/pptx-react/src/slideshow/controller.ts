import type { SlideTransition } from '@betteroffice/pptx';
import { clickSteps, type SlideTimeline } from './timeline';
import { playedTransition } from './transitions';

/** A slide the show plays. */
export interface SlideshowSlide {
  id: string;
  transition: SlideTransition | null;
  /** `false` when the slide has no effects, so the show need not read them. */
  animated?: boolean;
}

/**
 * Where a slideshow is, for a presenter view a host draws.
 * @experimental
 */
export interface PptxSlideshowSnapshot {
  /** A show runs, in the editor's overlay or for a host. */
  running: boolean;
  slideId: string | null;
  /** The slide's place among the slides the show plays, from 0. */
  index: number;
  /** How many slides the show plays: every slide not hidden, and the one it started from. */
  count: number;
  /** Click steps played on the slide: 0 as it appears. */
  step: number;
  /** Click steps the slide has; `null` until its effects are read. */
  steps: number | null;
  /** The slide a click past the slide's last step shows; `null` on the last slide. */
  nextSlideId: string | null;
  /** The slide's transition plays. */
  transitioning: boolean;
  /** Effects of the current step still play. */
  animating: boolean;
}

export interface SlideshowControllerOptions {
  /** The slides the show plays, in order. */
  slides(): readonly SlideshowSlide[];
  /** A slide's timeline once read; `null` before. */
  timeline(slideId: string): SlideTimeline | null;
  /** Reads a slide's timeline, so `timeline` returns it. */
  load(slideId: string): Promise<unknown>;
  now(): number;
  schedule(callback: () => void, ms: number): () => void;
}

/** What to paint at a moment. */
export interface SlideshowFrame {
  slideId: string;
  step: number;
  /** Milliseconds into the step; `Infinity` shows its end. */
  elapsed: number;
  transition: { from: { slideId: string; step: number } | null; transition: SlideTransition; progress: number } | null;
}

type Phase =
  | { kind: 'play'; startedAt: number; transition: { from: { slideId: string; step: number } | null; transition: SlideTransition } | null }
  | { kind: 'still' };

export interface SlideshowController {
  subscribe(listener: () => void): () => void;
  getSnapshot(): PptxSlideshowSnapshot;
  /**
   * Starts at the slide at `index`, playing its transition and its effects as it appears; returns
   * the run, which `stop` takes to end only that run.
   */
  start(index: number, step?: number): number;
  /** Ends the show, or only the run `start` returned when given one. */
  stop(run?: number): void;
  /** The next step, or the next slide after the last one; a click past the last step obeys the slide's advance on click. */
  next(options?: { click?: boolean }): void;
  /** The previous step's end, or the previous slide's last step. */
  previous(): void;
  /** Shows a slide at a step's end, without its transition. */
  goTo(index: number, step?: number): void;
  frame(): SlideshowFrame | null;
  /**
   * Reschedules after the slides or their effects changed. The show follows its slide by id, and
   * when it is gone shows the slide that took its place.
   */
  refresh(): void;
  dispose(): void;
}

const STOPPED: PptxSlideshowSnapshot = Object.freeze({ running: false, slideId: null, index: 0, count: 0, step: 0, steps: null,
  nextSlideId: null, transitioning: false, animating: false });

export function createSlideshowController(options: SlideshowControllerOptions): SlideshowController {
  const listeners = new Set<() => void>();
  let running = false;
  let run = 0;
  let index = 0;
  let slideId: string | null = null;
  /** The show's slide ids when it last found its slide, to tell which slide took a deleted one's place. */
  let known: readonly string[] = [];
  let step = 0;
  let lastStep = false;
  let phase: Phase = { kind: 'still' };
  /** When the slide finished appearing; its advance after a time counts from then. */
  let appeared = 0;
  let snapshot: PptxSlideshowSnapshot = STOPPED;
  let cancel: (() => void) | null = null;
  let disposed = false;

  const slides = () => options.slides();
  function land(list: readonly SlideshowSlide[], at: number): void {
    index = at;
    slideId = list[at]?.id ?? null;
    known = list.map((slide) => slide.id);
  }
  /** The shown slide's place, found by its id; a slide that left the show gives way to the one after it. */
  function position(): number {
    const list = slides();
    if (!list.length) return 0;
    const at = slideId === null ? -1 : list.findIndex((slide) => slide.id === slideId);
    if (at >= 0) {
      land(list, at);
      return at;
    }
    const from = slideId === null ? -1 : known.indexOf(slideId);
    let next = -1;
    for (let k = from + 1; from >= 0 && next < 0 && k < known.length; k++) {
      next = list.findIndex((slide) => slide.id === known[k]);
    }
    if (next < 0) next = from >= 0 ? list.length - 1 : Math.max(0, Math.min(index, list.length - 1));
    land(list, next);
    step = 0;
    lastStep = false;
    phase = { kind: 'still' };
    appeared = options.now();
    return next;
  }
  const current = () => slides()[position()];
  const stepsOf = (id: string | undefined) => {
    const timeline = id ? options.timeline(id) : null;
    if (timeline) return clickSteps(timeline);
    return slides().find((slide) => slide.id === id)?.animated === false ? 0 : null;
  };
  const transitionMs = () => phase.kind === 'play' && phase.transition ? phase.transition.transition.durationMs : 0;
  const stepDuration = () => {
    const slide = current();
    const timeline = slide ? options.timeline(slide.id) : null;
    return timeline?.steps[step]?.duration ?? 0;
  };
  const EMPTY: SlideTimeline = { steps: [{ effects: [], duration: 0 }], effects: [] };

  function compute(): PptxSlideshowSnapshot {
    const list = slides();
    if (!running || !list.length) return STOPPED;
    const at = position();
    const slide = list[at]!;
    const now = options.now();
    const elapsed = phase.kind === 'play' ? now - phase.startedAt : Infinity;
    const transitioning = phase.kind === 'play' && phase.transition !== null && elapsed < transitionMs();
    const animating = phase.kind === 'play' && elapsed - transitionMs() < stepDuration();
    return { running: true, slideId: slide.id, index: at, count: list.length, step, steps: stepsOf(slide.id),
      nextSlideId: list[at + 1]?.id ?? null, transitioning, animating };
  }

  function publish(): void {
    const next = compute();
    const same = Object.keys(next).every((key) =>
      next[key as keyof PptxSlideshowSnapshot] === snapshot[key as keyof PptxSlideshowSnapshot]);
    if (same) return;
    snapshot = Object.freeze(next);
    for (const listener of [...listeners]) listener();
  }

  function reschedule(): void {
    cancel?.();
    cancel = null;
    if (!running || disposed) return;
    const slide = current();
    if (!slide) return;
    const timeline = options.timeline(slide.id) ?? (slide.animated === false ? EMPTY : null);
    if (!timeline) {
      void options.load(slide.id).then(() => {
        if (lastStep && current()?.id === slide.id) {
          step = stepsOf(slide.id) ?? 0;
          lastStep = false;
        }
        reschedule();
        publish();
      }, () => undefined);
      return;
    }
    const neighbor = slides()[position() + 1];
    if (neighbor && neighbor.animated !== false && !options.timeline(neighbor.id)) {
      void options.load(neighbor.id).catch(() => undefined);
    }
    const now = options.now();
    const elapsed = phase.kind === 'play' ? now - phase.startedAt : Infinity;
    const playEnd = transitionMs() + stepDuration();
    const waits: number[] = [];
    if (phase.kind === 'play' && elapsed < playEnd) {
      if (elapsed < transitionMs()) waits.push(transitionMs() - elapsed);
      waits.push(playEnd - elapsed);
    }
    const after = slide.transition?.advanceAfterMs;
    const advanceAt = after !== undefined && step >= clickSteps(timeline) && position() < slides().length - 1
      ? Math.max(appeared + after, phase.kind === 'play' ? phase.startedAt + playEnd : now) : null;
    if (advanceAt !== null) waits.push(Math.max(0, advanceAt - now));
    if (!waits.length) return;
    cancel = options.schedule(() => {
      cancel = null;
      if (advanceAt !== null && options.now() >= advanceAt && current()?.id === slide.id && step >= clickSteps(timeline)) {
        advance(false);
        return;
      }
      reschedule();
      publish();
    }, Math.min(...waits));
  }

  /** Plays the current step, the slide's transition first when it enters. */
  function play(transition: { from: { slideId: string; step: number } | null; transition: SlideTransition } | null,
    entering: boolean): void {
    const now = options.now();
    phase = { kind: 'play', startedAt: now, transition };
    if (entering) appeared = now + (transition?.transition.durationMs ?? 0);
    publish();
    reschedule();
  }

  function advance(click: boolean): void {
    const slide = current();
    if (!running || !slide) return;
    const steps = stepsOf(slide.id);
    if (steps === null) {
      void options.load(slide.id).then(() => {
        if (current()?.id === slide.id && stepsOf(slide.id) !== null) advance(click);
      }, () => undefined);
      return;
    }
    if (step < steps) {
      step += 1;
      play(null, false);
      return;
    }
    const list = slides();
    const at = position();
    const next = list[at + 1];
    if (!next || click && !(slide.transition?.advanceOnClick ?? true)) return;
    const from = { slideId: slide.id, step };
    land(list, at + 1);
    step = 0;
    lastStep = false;
    const transition = playedTransition(next.transition);
    play(transition ? { from, transition } : null, true);
  }

  function show(target: number, at: number | 'last'): void {
    const list = slides();
    if (!running || !list.length) return;
    land(list, Math.max(0, Math.min(target, list.length - 1)));
    const steps = stepsOf(slideId!);
    if (at === 'last') {
      step = steps ?? 0;
      lastStep = steps === null;
    } else {
      step = Math.max(0, Math.min(at, steps ?? at));
      lastStep = false;
    }
    phase = { kind: 'still' };
    appeared = options.now();
    publish();
    reschedule();
  }

  return {
    subscribe(listener) {
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    getSnapshot() {
      return snapshot;
    },
    start(target, at = 0) {
      if (disposed) return run;
      const list = slides();
      if (!list.length) return run;
      running = true;
      run += 1;
      land(list, Math.max(0, Math.min(target, list.length - 1)));
      step = Math.max(0, at);
      lastStep = false;
      if (step > 0) {
        show(index, step);
        return run;
      }
      const transition = playedTransition(list[index]!.transition);
      play(transition ? { from: null, transition } : null, true);
      return run;
    },
    stop(which) {
      if (which !== undefined && which !== run) return;
      running = false;
      cancel?.();
      cancel = null;
      phase = { kind: 'still' };
      publish();
    },
    next(nextOptions) {
      advance(nextOptions?.click ?? false);
    },
    previous() {
      const slide = current();
      if (!running || !slide) return;
      if (step > 0) {
        step -= 1;
        phase = { kind: 'still' };
        publish();
        reschedule();
        return;
      }
      const at = position();
      if (at > 0) show(at - 1, 'last');
    },
    goTo(target, at = 0) {
      show(target, at);
    },
    frame() {
      const slide = current();
      if (!running || !slide) return null;
      if (phase.kind === 'still') return { slideId: slide.id, step, elapsed: Infinity, transition: null };
      const elapsed = options.now() - phase.startedAt;
      const duration = transitionMs();
      if (phase.transition && elapsed < duration) {
        return { slideId: slide.id, step, elapsed: 0,
          transition: { from: phase.transition.from, transition: phase.transition.transition, progress: elapsed / duration } };
      }
      return { slideId: slide.id, step, elapsed: elapsed - duration, transition: null };
    },
    refresh() {
      if (!running) return;
      if (!slides().length) {
        this.stop();
        return;
      }
      const steps = stepsOf(current()!.id);
      if (steps !== null && step > steps) step = steps;
      publish();
      reschedule();
    },
    dispose() {
      disposed = true;
      running = false;
      cancel?.();
      cancel = null;
      listeners.clear();
    },
  };
}
