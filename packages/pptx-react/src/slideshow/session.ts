import { paintSlide, sizeCanvasForSlide } from '@betteroffice/pptx';
import type { CanvasImageResolver, PaintFontCoverage, SlideDisplayList, SlideMotion } from '@betteroffice/pptx';
import { createSlideshowController, type SlideshowController, type SlideshowFrame, type SlideshowSlide } from './controller';
import { clickSteps, paintStates, paragraphGroups, slideTimeline, type SlideTimeline } from './timeline';
import { paintTransition } from './transitions';

/** A slide's frame and the images it paints with, held until `release`. */
export interface SlideshowFrameLease {
  frame: SlideDisplayList;
  resolveImage: CanvasImageResolver;
  release(): void;
}

/** Where a slideshow reads its slides, by their place in the show. */
export interface SlideshowSource {
  slides(): readonly SlideshowSlide[];
  frame(index: number): Promise<SlideshowFrameLease>;
  /** A slide's effects; without it the slides play none. */
  motion?(index: number): Promise<SlideMotion>;
  /** Changes whenever the slide would paint differently. */
  revision?(index: number): string | null;
  fontCoverage?: PaintFontCoverage;
  onError?(error: unknown): void;
}

/** Plays a slideshow into the canvases attached to it. */
export interface SlideshowSession {
  readonly controller: SlideshowController;
  /**
   * Plays the show into `canvas`, fitted in `box()` CSS pixels at its window's pixel ratio, with
   * any other canvases attached; a canvas whose window closed is dropped.
   */
  attach(canvas: HTMLCanvasElement, box: () => { width: number; height: number },
    onPaint?: (slideId: string, frame: SlideDisplayList, scale: number) => void): () => void;
  /** Repaints the attached canvases, as after a resize. */
  repaint(): void;
  /** Paints slide `index` as it is at the end of click step `step` into `canvas`, `cssWidth` CSS pixels wide. */
  paintStill(index: number, step: number, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  /** Reads a slide's effects, so its steps are known. */
  prepare(index: number): Promise<SlideTimeline>;
  dispose(): void;
}

interface Prepared {
  revision: string | null;
  list: SlideDisplayList;
  timeline: SlideTimeline;
}

interface Target {
  canvas: HTMLCanvasElement;
  box: () => { width: number; height: number };
  onPaint?: (slideId: string, frame: SlideDisplayList, scale: number) => void;
  generation: number;
  shown: number;
  /** The animation frame requested, in the window that requested it. */
  frameRequest: { view: Window; id: number } | null;
  /** The still frame painted or being painted, so the same one is not painted again. */
  still: string | null;
}

const EMPTY_TIMELINE: SlideTimeline = slideTimeline({}, () => []);

/**
 * Paints a slide as it is at the end of click step `step` into `canvas`, `cssWidth` CSS pixels
 * wide at its window's pixel ratio.
 */
export async function paintSlideAtStep(lease: SlideshowFrameLease, motion: SlideMotion, step: number,
  canvas: HTMLCanvasElement, cssWidth: number, fontCoverage?: PaintFontCoverage): Promise<void> {
  const view = windowOf(canvas);
  if (!view) return;
  const timeline = slideTimeline(motion, (shapeId) => paragraphGroups(lease.frame, shapeId));
  const scale = cssWidth / lease.frame.width;
  const dpr = view.devicePixelRatio || 1;
  const states = paintStates(timeline, lease.frame, Math.max(0, Math.min(step, clickSteps(timeline))), Infinity);
  const buffer = canvas.ownerDocument.createElement('canvas');
  const context = buffer.getContext('2d');
  if (!context) return;
  sizeCanvasForSlide(buffer, lease.frame, dpr, scale);
  await paintSlide(context, lease.frame, dpr, scale, { resolveImage: lease.resolveImage, fontCoverage,
    shapeStates: states.shapes, paragraphStates: states.paragraphs });
  sizeCanvasForSlide(canvas, lease.frame, dpr, scale);
  canvas.getContext('2d')?.drawImage(buffer, 0, 0);
}

/** The window a canvas paints in; `null` once that window closed. */
function windowOf(canvas: HTMLCanvasElement): Window | null {
  const owner = canvas.ownerDocument;
  if (owner) return owner.defaultView;
  return typeof window === 'undefined' ? null : window;
}

function cancelFrame(target: Target): void {
  const request = target.frameRequest;
  target.frameRequest = null;
  try { request?.view.cancelAnimationFrame(request.id); } catch {}
}

export function createSlideshowSession(source: SlideshowSource): SlideshowSession {
  const prepared = new Map<string, Prepared>();
  const preparing = new Map<string, Promise<SlideTimeline>>();
  const targets = new Set<Target>();
  let disposed = false;
  const indexOf = (slideId: string) => source.slides().findIndex((slide) => slide.id === slideId);

  async function prepareSlide(index: number): Promise<SlideTimeline> {
    const slide = source.slides()[index];
    if (!slide || !source.motion || slide.animated === false) return EMPTY_TIMELINE;
    const revision = source.revision?.(index) ?? null;
    const known = prepared.get(slide.id);
    if (known && known.revision === revision) return known.timeline;
    const pending = preparing.get(slide.id);
    if (pending) return pending;
    const work = (async () => {
      const lease = await source.frame(index);
      try {
        const motion = source.motion ? await source.motion(index) : {};
        const timeline = slideTimeline(motion, (shapeId) => paragraphGroups(lease.frame, shapeId));
        prepared.set(slide.id, { revision, list: lease.frame, timeline });
        return timeline;
      } finally { lease.release(); }
    })();
    preparing.set(slide.id, work);
    try { return await work; } finally { if (preparing.get(slide.id) === work) preparing.delete(slide.id); }
  }

  const controller = createSlideshowController({
    slides: () => source.slides(),
    timeline: (slideId) => prepared.get(slideId)?.timeline ??
      (source.motion && source.slides().find((slide) => slide.id === slideId)?.animated !== false ? null : EMPTY_TIMELINE),
    load: (slideId) => prepareSlide(indexOf(slideId)),
    now: () => performance.now(),
    schedule: (callback, ms) => {
      const timer = setTimeout(callback, ms);
      return () => clearTimeout(timer);
    },
  });

  /** Stops playing into a canvas. */
  function detach(target: Target): void {
    targets.delete(target);
    cancelFrame(target);
  }

  /** Asks the canvas's window for a frame; a canvas whose window closed is detached. */
  function requestFrame(target: Target, callback: () => void): void {
    const view = windowOf(target.canvas);
    if (!view) {
      detach(target);
      return;
    }
    target.frameRequest = { view, id: view.requestAnimationFrame(callback) };
  }

  function fit(target: Target, list: SlideDisplayList): { scale: number; dpr: number } {
    const box = target.box();
    const scale = Math.min(box.width / list.width, box.height / list.height);
    return { scale: Number.isFinite(scale) && scale > 0 ? scale : 1, dpr: windowOf(target.canvas)?.devicePixelRatio || 1 };
  }

  /** The frame of the slide whose effects play, kept across the frames that paint them. */
  interface Held { slideId: string; revision: string | null; lease: SlideshowFrameLease; users: number; kept: boolean }
  let held: Held | null = null;
  const drop = (entry: Held) => {
    entry.users -= 1;
    if (entry.users === 0 && !entry.kept) entry.lease.release();
  };
  function unhold(): void {
    if (!held) return;
    held.kept = false;
    if (held.users === 0) held.lease.release();
    held = null;
  }
  /** A slide's frame: the held one when it is current, else a new lease, held when `keep`. */
  async function acquire(index: number, keep: boolean): Promise<{ lease: SlideshowFrameLease; done(): void }> {
    const slideId = source.slides()[index]?.id ?? '';
    const revision = source.revision?.(index) ?? null;
    if (held && held.slideId === slideId && held.revision === revision) {
      const entry = held;
      entry.users += 1;
      return { lease: entry.lease, done: () => drop(entry) };
    }
    const lease = await source.frame(index);
    if (!keep) return { lease, done: () => lease.release() };
    unhold();
    const entry: Held = { slideId, revision, lease, users: 1, kept: true };
    held = entry;
    return { lease, done: () => drop(entry) };
  }

  /** Paints a slide at a moment of a step into a new canvas, sized by `sizing` from the slide. */
  async function bitmap(index: number, step: number, elapsed: number, owner: Document,
    sizing: (list: SlideDisplayList) => { scale: number; dpr: number }, keep = false) {
    const { lease, done } = await acquire(index, keep);
    try {
      const timeline = prepared.get(source.slides()[index]?.id ?? '')?.timeline ?? EMPTY_TIMELINE;
      const { scale, dpr } = sizing(lease.frame);
      const buffer = owner.createElement('canvas');
      const context = buffer.getContext('2d');
      if (!context) return null;
      sizeCanvasForSlide(buffer, lease.frame, dpr, scale);
      const states = paintStates(timeline, lease.frame, step, elapsed);
      await paintSlide(context, lease.frame, dpr, scale, { resolveImage: lease.resolveImage, fontCoverage: source.fontCoverage,
        shapeStates: states.shapes, paragraphStates: states.paragraphs });
      return { canvas: buffer, list: lease.frame, scale, dpr };
    } finally { done(); }
  }

  function same(left: SlideshowFrame | null, right: SlideshowFrame | null): boolean {
    return Boolean(left && right) && left!.slideId === right!.slideId && left!.step === right!.step &&
      Boolean(left!.transition) === Boolean(right!.transition);
  }

  /**
   * Reads a slide's effects unless they are known; `null` when there is nothing to wait for. Effects
   * known from an earlier revision play until the new read lands, so shapes an entrance hides do
   * not show meanwhile.
   */
  function ready(index: number): Promise<SlideTimeline> | null {
    const slide = source.slides()[index];
    if (!source.motion || !slide || slide.animated === false) return null;
    const known = prepared.get(slide.id);
    if (!known) return prepareSlide(index);
    if (known.revision !== (source.revision?.(index) ?? null)) {
      void prepareSlide(index).then(() => {
        if (disposed) return;
        controller.refresh();
        repaint();
      }, (error) => { if (!disposed) source.onError?.(error); });
    }
    return null;
  }

  async function render(target: Target): Promise<void> {
    if (disposed || !targets.has(target)) return;
    if (!windowOf(target.canvas)) {
      detach(target);
      return;
    }
    const generation = ++target.generation;
    const frame = controller.frame();
    if (!frame) return;
    const index = indexOf(frame.slideId);
    if (index < 0) return;
    const owner = target.canvas.ownerDocument;
    const sizing = (list: SlideDisplayList) => fit(target, list);
    const duration = prepared.get(frame.slideId)?.timeline.steps[frame.step]?.duration ?? 0;
    const box = target.box();
    const still = !frame.transition && !(frame.elapsed < duration)
      ? `${frame.slideId}|${frame.step}|${box.width}x${box.height}|${windowOf(target.canvas)?.devicePixelRatio || 1}|${
        source.revision?.(index) ?? ''}` : null;
    if (still !== null && target.still === still) return;
    target.still = still;
    try {
      const reading = ready(index);
      if (reading) await reading;
      if (frame.transition) {
        const fromIndex = frame.transition.from ? indexOf(frame.transition.from.slideId) : -1;
        const before = fromIndex >= 0 ? ready(fromIndex) : null;
        if (before) await before;
        const [from, to] = await Promise.all([
          fromIndex >= 0 ? bitmap(fromIndex, frame.transition.from!.step, Infinity, owner, sizing) : null,
          bitmap(index, frame.step, 0, owner, sizing),
        ]);
        if (!to) return;
        const play = () => {
          target.frameRequest = null;
          if (disposed || !targets.has(target) || target.generation !== generation) return;
          const now = controller.frame();
          if (!now?.transition || now.slideId !== frame.slideId) {
            void render(target);
            return;
          }
          if (!windowOf(target.canvas)) {
            detach(target);
            return;
          }
          sizeCanvasForSlide(target.canvas, to.list, to.dpr, to.scale);
          const context = target.canvas.getContext('2d');
          if (context) paintTransition(context, from?.canvas ?? null, to.canvas, now.transition.transition, now.transition.progress,
            target.canvas.width, target.canvas.height);
          target.shown = generation;
          requestFrame(target, play);
        };
        play();
        return;
      }
      const animating = Number.isFinite(frame.elapsed) && frame.elapsed < duration;
      const painted = await bitmap(index, frame.step, frame.elapsed, owner, sizing, animating);
      if (!animating && held?.slideId === frame.slideId) unhold();
      if (!painted || disposed || !targets.has(target)) return;
      if (!windowOf(target.canvas)) {
        detach(target);
        return;
      }
      const now = controller.frame();
      if (generation < target.shown || !same(frame, now)) {
        if (target.still === still && generation === target.generation) target.still = null;
        return;
      }
      target.shown = generation;
      sizeCanvasForSlide(target.canvas, painted.list, painted.dpr, painted.scale);
      target.canvas.getContext('2d')?.drawImage(painted.canvas, 0, 0);
      target.onPaint?.(frame.slideId, painted.list, painted.scale);
      const timeline = prepared.get(frame.slideId)?.timeline;
      if (generation === target.generation && timeline && Number.isFinite(frame.elapsed) &&
        frame.elapsed < (timeline.steps[frame.step]?.duration ?? 0)) {
        requestFrame(target, () => {
          target.frameRequest = null;
          void render(target);
        });
      }
    } catch (error) {
      if (target.still === still) target.still = null;
      if (!disposed && targets.has(target)) source.onError?.(error);
    }
  }

  function repaint(): void {
    for (const target of [...targets]) {
      cancelFrame(target);
      void render(target);
    }
  }

  let lastFrameKey = '';
  const offController = controller.subscribe(() => {
    const frame = controller.frame();
    if (!controller.getSnapshot().running || held && held.slideId !== frame?.slideId) unhold();
    const key = frame ? `${frame.slideId}:${frame.step}:${Boolean(frame.transition)}:${frame.elapsed === Infinity}` : '';
    if (key === lastFrameKey) return;
    lastFrameKey = key;
    repaint();
  });

  return {
    controller,
    attach(canvas, box, onPaint) {
      const target: Target = { canvas, box, ...(onPaint ? { onPaint } : {}), generation: 0, shown: 0, frameRequest: null,
        still: null };
      targets.add(target);
      void render(target);
      return () => detach(target);
    },
    repaint() {
      lastFrameKey = '';
      for (const id of [...prepared.keys()]) if (indexOf(id) < 0) prepared.delete(id);
      controller.refresh();
      const frame = controller.frame();
      const reading = frame ? ready(indexOf(frame.slideId)) : null;
      if (reading) {
        void reading.then(() => {
          if (disposed) return;
          controller.refresh();
          repaint();
        }, (error) => { if (!disposed) source.onError?.(error); });
      }
      repaint();
    },
    async paintStill(index, step, canvas, cssWidth) {
      if (!windowOf(canvas)) return;
      const reading = ready(index);
      if (reading) await reading;
      const lease = await source.frame(index);
      try {
        const view = windowOf(canvas);
        if (!view) return;
        const timeline = prepared.get(source.slides()[index]?.id ?? '')?.timeline ?? EMPTY_TIMELINE;
        const scale = cssWidth / lease.frame.width;
        const dpr = view.devicePixelRatio || 1;
        const states = paintStates(timeline, lease.frame, Math.max(0, Math.min(step, clickSteps(timeline))), Infinity);
        const buffer = canvas.ownerDocument.createElement('canvas');
        const context = buffer.getContext('2d');
        if (!context) return;
        sizeCanvasForSlide(buffer, lease.frame, dpr, scale);
        await paintSlide(context, lease.frame, dpr, scale, { resolveImage: lease.resolveImage, fontCoverage: source.fontCoverage,
          shapeStates: states.shapes, paragraphStates: states.paragraphs });
        sizeCanvasForSlide(canvas, lease.frame, dpr, scale);
        canvas.getContext('2d')?.drawImage(buffer, 0, 0);
      } finally { lease.release(); }
    },
    prepare: prepareSlide,
    dispose() {
      if (disposed) return;
      disposed = true;
      unhold();
      offController();
      controller.dispose();
      for (const target of targets) cancelFrame(target);
      targets.clear();
      prepared.clear();
    },
  };
}
