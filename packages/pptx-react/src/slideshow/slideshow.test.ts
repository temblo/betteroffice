import { describe, expect, test } from 'bun:test';
import type { AnimationSnapshot, SlideDisplayList, SlideMotion, SlideTransition } from '@betteroffice/pptx';
import { createSlideshowController, type SlideshowSlide } from './controller';
import { clickSteps, paintStates, paragraphGroups, slideTimeline, type SlideTimeline } from './timeline';
import { playedTransition } from './transitions';

function effect(id: string, shapeId: string, overrides: Partial<AnimationSnapshot> = {}): AnimationSnapshot {
  return { id, shapeId, class: 'entrance', effect: 'fade', trigger: 'onClick', delayMs: 0, durationMs: 500, ...overrides };
}

const box = (shapeId: string, x: number, y: number, levels: number[] = []) => ({
  kind: 'textBox' as const, objectId: 1, shapeId, x, y, w: 100, h: 50, anchor: 'top' as const, lines: [],
  paragraphs: levels.map((level, index) => ({ level, runs: [{ text: index === 2 ? '' : `p${index}`, fontFamily: 'A',
    fontSizePt: 12, color: '#000000' }] })),
});

const list: SlideDisplayList = { contractVersion: 1, width: 400, height: 300, primitives: [
  box('title', 0, 0), box('body', 100, 100, [0, 1, 0, 0]), box('badge', 300, 200), box('child', 50, 250),
] };

describe('slide timelines', () => {
  test('on-click effects start steps, with-previous ones start together and after-previous ones wait', () => {
    const motion: SlideMotion = { animations: [
      effect('auto', 'title', { trigger: 'withPrevious' }),
      effect('a', 'badge'),
      effect('b', 'title', { trigger: 'withPrevious', delayMs: 200, durationMs: 1000 }),
      effect('c', 'badge', { class: 'emphasis', effect: 'spin', trigger: 'afterPrevious', delayMs: 100, durationMs: 400 }),
      effect('d', 'title', { class: 'exit', trigger: 'withPrevious', durationMs: 300 }),
      effect('e', 'body'),
    ] };
    const timeline = slideTimeline(motion, () => []);
    expect(clickSteps(timeline)).toBe(2);
    expect(timeline.steps.map((step) => step.effects.map((entry) => [entry.effect.id, entry.start]))).toEqual([
      [['auto', 0]], [['a', 0], ['b', 200], ['c', 1300], ['d', 1200]], [['e', 0]]]);
    expect(timeline.steps.map((step) => step.duration)).toEqual([500, 1700, 500]);
  });

  test('a by-paragraph build plays each first-level paragraph group with text as its own step', () => {
    expect(paragraphGroups(list, 'body')).toEqual([[0, 1], [3, 3]]);
    const motion: SlideMotion = { animations: [effect('build', 'body', { byParagraph: true, effect: 'fly', direction: 'left' })] };
    const timeline = slideTimeline(motion, (id) => paragraphGroups(list, id));
    expect(clickSteps(timeline)).toBe(2);
    expect(timeline.effects.map((entry) => entry.paragraphs)).toEqual([[0, 1], [3, 3]]);
    const first = paintStates(timeline, list, 0, Infinity);
    expect([...first.paragraphs.get('body')!.entries()].map(([index, state]) => [index, state.hidden])).toEqual([
      [0, true], [1, true], [3, true]]);
    const halfway = paintStates(timeline, list, 1, 250);
    const moving = halfway.paragraphs.get('body')!.get(0)!;
    expect(moving.hidden).toBeUndefined();
    expect(moving.matrix![4]).toBeLessThan(0);
    expect(halfway.paragraphs.get('body')!.get(3)).toEqual({ hidden: true });
    const done = paintStates(timeline, list, 2, Infinity);
    expect(done.paragraphs.get('body')?.size ?? 0).toBe(0);
  });

  test('entrances start hidden, exits hide at their end and emphasis holds its end state', () => {
    const motion: SlideMotion = { members: { title: ['child'] }, animations: [
      effect('in', 'title', { effect: 'zoom', direction: 'object' }),
      effect('out', 'badge', { class: 'exit', effect: 'wipe', direction: 'left', trigger: 'afterPrevious' }),
      effect('grow', 'body', { class: 'emphasis', effect: 'growShrink', amount: 200, direction: 'horizontal' }),
      effect('fade', 'body', { class: 'emphasis', effect: 'transparency', amount: 75, trigger: 'withPrevious' }),
    ] };
    const timeline = slideTimeline(motion, () => []);
    const start = paintStates(timeline, list, 0, Infinity);
    expect(start.shapes.get('title')).toEqual({ hidden: true });
    expect(start.shapes.get('child'), 'a group hides the shapes inside').toEqual({ hidden: true });
    expect(start.shapes.has('badge')).toBe(false);
    const wiping = paintStates(timeline, list, 1, 750).shapes.get('badge')!;
    expect(wiping.clip, 'the left half is wiped away first').toEqual({ x: 350, y: 0, width: 50, height: 300 });
    const shown = paintStates(timeline, list, 1, Infinity);
    expect(shown.shapes.has('title')).toBe(false);
    expect(shown.shapes.get('badge')).toEqual({ hidden: true });
    const held = paintStates(timeline, list, 2, Infinity).shapes.get('body')!;
    expect(held.opacity).toBeCloseTo(0.25);
    expect(held.matrix![0]).toBeCloseTo(2);
    expect(held.matrix![3]).toBeCloseTo(1);
  });

  test('unplayed effects play as appear or disappear and others leave the shape alone', () => {
    const motion: SlideMotion = { animations: [
      effect('path', 'title', { class: 'path', effect: undefined, durationMs: 2000 }),
      effect('in', 'badge', { effect: undefined }),
      effect('out', 'body', { class: 'exit', effect: undefined }),
    ] };
    const timeline = slideTimeline(motion, () => []);
    expect(paintStates(timeline, list, 0, Infinity).shapes.get('badge')).toEqual({ hidden: true });
    expect(paintStates(timeline, list, 1, 1000).shapes.has('title')).toBe(false);
    const late = paintStates(timeline, list, 3, 1);
    expect(late.shapes.has('badge')).toBe(false);
    expect(late.shapes.get('body')).toEqual({ hidden: true });
  });
});

function clock() {
  let now = 0;
  const timers: { at: number; callback: () => void; live: boolean }[] = [];
  return {
    now: () => now,
    schedule(callback: () => void, ms: number) {
      const timer = { at: now + ms, callback, live: true };
      timers.push(timer);
      return () => { timer.live = false; };
    },
    advance(ms: number) {
      const target = now + ms;
      for (;;) {
        const due = timers.filter((timer) => timer.live && timer.at <= target).sort((a, b) => a.at - b.at)[0];
        if (!due) break;
        due.live = false;
        now = due.at;
        due.callback();
      }
      now = target;
    },
  };
}

const push: SlideTransition = { kind: 'push', direction: 'left', durationMs: 1000, advanceOnClick: true };

function show(slides: SlideshowSlide[], motions: Record<string, SlideMotion>) {
  const time = clock();
  const timelines = new Map<string, SlideTimeline>();
  const controller = createSlideshowController({
    slides: () => slides,
    timeline: (id) => timelines.get(id) ?? null,
    load: async (id) => { timelines.set(id, slideTimeline(motions[id] ?? {}, () => [])); },
    now: time.now,
    schedule: time.schedule,
  });
  for (const slide of slides) timelines.set(slide.id, slideTimeline(motions[slide.id] ?? {}, () => []));
  return { controller, time };
}

describe('slideshow controller', () => {
  const slides: SlideshowSlide[] = [{ id: 'a', transition: null }, { id: 'b', transition: push },
    { id: 'c', transition: { ...push, kind: 'fade', advanceOnClick: false } }];
  const motions: Record<string, SlideMotion> = {
    a: { animations: [effect('a1', 'title'), effect('a2', 'badge')] },
    b: { animations: [effect('b0', 'title', { trigger: 'afterPrevious', durationMs: 400 })] },
  };

  test('next steps through builds before the next slide and plays its transition', () => {
    const { controller, time } = show(slides, motions);
    controller.start(0);
    expect(controller.getSnapshot()).toMatchObject({ running: true, slideId: 'a', step: 0, steps: 2, nextSlideId: 'b', count: 3 });
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 1, animating: true });
    time.advance(500);
    expect(controller.getSnapshot().animating).toBe(false);
    controller.next();
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'b', step: 0, transitioning: true });
    expect(controller.frame()?.transition).toMatchObject({ from: { slideId: 'a', step: 2 }, progress: 0 });
    time.advance(1000);
    expect(controller.getSnapshot()).toMatchObject({ transitioning: false, animating: true });
    expect(controller.frame()).toMatchObject({ slideId: 'b', step: 0, elapsed: 0, transition: null });
    time.advance(400);
    expect(controller.getSnapshot().animating).toBe(false);
  });

  test('previous shows the previous step, then the previous slide at its last step, without transitions', () => {
    const { controller } = show(slides, motions);
    controller.start(0);
    controller.next();
    controller.previous();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 0 });
    expect(controller.frame()).toMatchObject({ elapsed: Infinity, transition: null });
    controller.goTo(1);
    controller.previous();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 2 });
    controller.previous();
    controller.previous();
    controller.previous();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 0 });
  });

  test('a click past the last step obeys advance on click, and a slide advances after its time', () => {
    const timed = [{ id: 'a', transition: { kind: 'none', durationMs: 0, advanceOnClick: false, advanceAfterMs: 3000 } },
      { id: 'b', transition: push }, { id: 'c', transition: null }];
    const { controller, time } = show(timed, {});
    controller.start(0);
    controller.next({ click: true });
    expect(controller.getSnapshot().slideId).toBe('a');
    time.advance(2999);
    expect(controller.getSnapshot().slideId).toBe('a');
    time.advance(1);
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'b', transitioning: true });
    controller.next({ click: true });
    expect(controller.getSnapshot().slideId).toBe('c');
    controller.next();
    expect(controller.getSnapshot().slideId).toBe('c');
  });

  test('a slide with effects waits for them before advancing after its time', () => {
    const timed = [{ id: 'a', transition: { ...push, advanceAfterMs: 100 } }, { id: 'b', transition: null }];
    const { controller, time } = show(timed, { a: { animations: [effect('auto', 'title', { trigger: 'withPrevious',
      durationMs: 2000 })] } });
    controller.start(0);
    expect(controller.getSnapshot().transitioning).toBe(true);
    time.advance(2500);
    expect(controller.getSnapshot().slideId).toBe('a');
    time.advance(500);
    expect(controller.getSnapshot().slideId).toBe('b');
  });

  test('a slide advances after its time from when it appeared, whatever its clicks', () => {
    const timed = [{ id: 'a', transition: { kind: 'none', durationMs: 0, advanceOnClick: true, advanceAfterMs: 1000 } },
      { id: 'b', transition: null }];
    const { controller, time } = show(timed, { a: { animations: [effect('a1', 'title'), effect('a2', 'badge')] } });
    controller.start(0);
    time.advance(300);
    controller.next();
    time.advance(600);
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 2, animating: true });
    time.advance(499);
    expect(controller.getSnapshot().slideId, 'the last step still plays').toBe('a');
    time.advance(1);
    expect(controller.getSnapshot().slideId, 'its time ran out while the step played').toBe('b');
  });

  test('a slide shown again with Previous at its last step advances after its time again', () => {
    const timed = [{ id: 'a', transition: { kind: 'none', durationMs: 0, advanceOnClick: true, advanceAfterMs: 500 } },
      { id: 'b', transition: null }];
    const { controller, time } = show(timed, { a: { animations: [effect('a1', 'title')] } });
    controller.start(0);
    controller.next();
    time.advance(500);
    expect(controller.getSnapshot().slideId).toBe('b');
    controller.previous();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'a', step: 1 });
    time.advance(499);
    expect(controller.getSnapshot().slideId).toBe('a');
    time.advance(1);
    expect(controller.getSnapshot().slideId).toBe('b');
  });

  test('the show follows its slide when slides are added, moved, hidden or deleted', () => {
    let slides: SlideshowSlide[] = ['a', 'b', 'c'].map((id) => ({ id, transition: null }));
    const time = clock();
    const motions: Record<string, SlideMotion> = { b: { animations: [effect('b1', 'title'), effect('b2', 'badge')] } };
    const controller = createSlideshowController({
      slides: () => slides,
      timeline: (id) => slideTimeline(motions[id] ?? {}, () => []),
      load: async () => undefined,
      now: time.now,
      schedule: time.schedule,
    });
    const at = (ids: string[]) => {
      slides = ids.map((id) => ({ id, transition: null }));
      controller.refresh();
      return controller.getSnapshot();
    };
    controller.start(1);
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'b', index: 1, step: 1 });
    expect(at(['x', 'a', 'b', 'c']), 'a slide added before it').toMatchObject({ slideId: 'b', index: 2, step: 1 });
    expect(at(['b', 'x', 'a', 'c']), 'it moved').toMatchObject({ slideId: 'b', index: 0, step: 1, nextSlideId: 'x' });
    expect(controller.frame()).toMatchObject({ slideId: 'b', step: 1 });
    expect(at(['x', 'b', 'c']), 'a slide deleted or hidden, and it moved back').toMatchObject({ slideId: 'b', index: 1, step: 1 });
    expect(at(['x', 'c']), 'it was deleted: the slide after it takes its place')
      .toMatchObject({ slideId: 'c', index: 1, step: 0 });
    expect(at(['x']), 'the last slide went: the one before it').toMatchObject({ slideId: 'x', index: 0, step: 0 });
    slides = ['x', 'y'].map((id) => ({ id, transition: null }));
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'y', index: 1 });
  });

  test('a cut or an unplayed transition shows the slide at once', () => {
    expect(playedTransition({ kind: 'cut', durationMs: 500, advanceOnClick: true })).toBeNull();
    expect(playedTransition({ kind: 'vortex', durationMs: 1500, advanceOnClick: true })).toBeNull();
    for (const kind of ['constructor', 'toString', '__proto__']) {
      expect(playedTransition({ kind, durationMs: 1500, advanceOnClick: true }), kind).toBeNull();
    }
    expect(playedTransition({ kind: 'cut', throughBlack: true, durationMs: 500, advanceOnClick: true })).not.toBeNull();
    const { controller } = show([{ id: 'a', transition: null }, { id: 'b', transition: { kind: 'vortex', durationMs: 1500,
      advanceOnClick: true } }], {});
    controller.start(0);
    controller.next();
    expect(controller.getSnapshot()).toMatchObject({ slideId: 'b', transitioning: false });
    controller.stop();
    expect(controller.getSnapshot().running).toBe(false);
  });
});
