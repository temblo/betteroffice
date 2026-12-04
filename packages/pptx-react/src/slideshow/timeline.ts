import type { AnimationSnapshot, ShapePaintState, SlideDisplayList, SlideMotion, SlidePrimitive } from '@betteroffice/pptx';

/** One effect placed in time within its step. */
export interface TimedEffect {
  effect: AnimationSnapshot;
  /** Its shape, `null` for one on something the deck does not model. */
  shapeId: string | null;
  /** The shapes it paints: its shape and, for a group, the shapes inside. */
  shapeIds: readonly string[];
  /** The paragraphs it plays on, for an effect on part of the text or a paragraph of a build. */
  paragraphs: readonly [number, number] | null;
  /** Milliseconds from the start of its step. */
  start: number;
  duration: number;
  step: number;
}

/** What one step plays: step 0 as the slide appears, each later one on a click. */
export interface SlideshowStep {
  effects: readonly TimedEffect[];
  /** When its last effect ends. */
  duration: number;
}

export interface SlideTimeline {
  steps: readonly SlideshowStep[];
  /** Every effect in the order it plays. */
  effects: readonly TimedEffect[];
}

/** The paint states of a slide at a moment: by shape, and by text box paragraph. */
export interface SlidePaintStates {
  shapes: Map<string, ShapePaintState>;
  paragraphs: Map<string, Map<number, ShapePaintState>>;
}

export interface ShapeBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

type Matrix = [number, number, number, number, number, number];

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** The paragraph ranges a by-paragraph build plays on a text box: each first-level paragraph with text and the deeper ones after it. */
export function paragraphGroups(list: SlideDisplayList, shapeId: string): [number, number][] {
  const box = list.primitives.find((primitive) => primitive.kind === 'textBox' && primitive.shapeId === shapeId);
  if (!box || box.kind !== 'textBox') return [];
  const top = Math.min(...box.paragraphs.map((paragraph) => paragraph.level));
  const groups: [number, number][] = [];
  box.paragraphs.forEach((paragraph, index) => {
    if (paragraph.runs.every((run) => run.text.length === 0)) return;
    const last = groups[groups.length - 1];
    if (last && paragraph.level > top) last[1] = index;
    else groups.push([index, index]);
  });
  return groups;
}

/**
 * Places a slide's effects in steps and time: an on-click effect starts a step, a with-previous one
 * starts with the one before it, and an after-previous one once everything before it in its step
 * has ended; each waits its delay. Effects before the first on-click one play as the slide appears.
 * A by-paragraph build plays one effect per paragraph group, each with the effect's trigger.
 */
export function slideTimeline(motion: SlideMotion, groupsOf: (shapeId: string) => readonly [number, number][]): SlideTimeline {
  const members = motion.members ?? {};
  const expanded: { effect: AnimationSnapshot; paragraphs: readonly [number, number] | null }[] = [];
  for (const effect of motion.animations ?? []) {
    const groups = effect.byParagraph && effect.shapeId ? groupsOf(effect.shapeId) : [];
    if (groups.length) for (const group of groups) expanded.push({ effect, paragraphs: group });
    else expanded.push({ effect, paragraphs: effect.paragraphs ?? null });
  }
  const steps: { groups: (typeof expanded)[] }[] = [{ groups: [] }];
  for (const entry of expanded) {
    const step = steps[steps.length - 1]!;
    if (entry.effect.trigger === 'onClick') steps.push({ groups: [[entry]] });
    else if (entry.effect.trigger === 'afterPrevious' || !step.groups.length) step.groups.push([entry]);
    else step.groups[step.groups.length - 1]!.push(entry);
  }
  const effects: TimedEffect[] = [];
  const placed = steps.map(({ groups }, index) => {
    let start = 0;
    const timed: TimedEffect[] = [];
    for (const group of groups) {
      let end = start;
      for (const { effect, paragraphs } of group) {
        const at = start + effect.delayMs;
        const entry: TimedEffect = { effect, shapeId: effect.shapeId, paragraphs, start: at, duration: effect.durationMs,
          step: index, shapeIds: effect.shapeId ? [effect.shapeId, ...members[effect.shapeId] ?? []] : [] };
        timed.push(entry);
        effects.push(entry);
        end = Math.max(end, at + effect.durationMs);
      }
      start = end;
    }
    return { effects: timed, duration: start };
  });
  return { steps: placed, effects };
}

/** Steps a slide plays on clicks. */
export function clickSteps(timeline: SlideTimeline): number {
  return timeline.steps.length - 1;
}

/** The rectangle the primitives of each shape cover, in slide pixels. */
export function shapeBounds(list: SlideDisplayList): Map<string, ShapeBounds> {
  const bounds = new Map<string, ShapeBounds>();
  const visit = (primitive: SlidePrimitive) => {
    if (!primitive.shapeId) return;
    const current = bounds.get(primitive.shapeId);
    if (!current) {
      bounds.set(primitive.shapeId, { x: primitive.x, y: primitive.y, width: primitive.w, height: primitive.h });
      return;
    }
    const right = Math.max(current.x + current.width, primitive.x + primitive.w);
    const bottom = Math.max(current.y + current.height, primitive.y + primitive.h);
    current.x = Math.min(current.x, primitive.x);
    current.y = Math.min(current.y, primitive.y);
    current.width = right - current.x;
    current.height = bottom - current.y;
  };
  for (const primitive of list.primitives) visit(primitive);
  return bounds;
}

function union(boxes: (ShapeBounds | undefined)[]): ShapeBounds | null {
  const found = boxes.filter((box): box is ShapeBounds => Boolean(box));
  if (!found.length) return null;
  const x = Math.min(...found.map((box) => box.x));
  const y = Math.min(...found.map((box) => box.y));
  return { x, y, width: Math.max(...found.map((box) => box.x + box.width)) - x,
    height: Math.max(...found.map((box) => box.y + box.height)) - y };
}

function multiply(left: Matrix, right: Matrix): Matrix {
  const [a, b, c, d, e, f] = left;
  const [g, h, i, j, k, l] = right;
  return [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f];
}

/** Moves by `dx`, `dy`, then scales and turns about the center of `box`. */
function about(box: ShapeBounds, dx: number, dy: number, scaleX: number, scaleY: number, degrees: number): Matrix {
  const cx = box.x + box.width / 2;
  const cy = box.y + box.height / 2;
  const radians = degrees * Math.PI / 180;
  const cos = Math.cos(radians);
  const sin = Math.sin(radians);
  const turn: Matrix = [cos * scaleX, sin * scaleX, -sin * scaleY, cos * scaleY, 0, 0];
  return multiply(multiply([1, 0, 0, 1, cx + dx, cy + dy], turn), [1, 0, 0, 1, -cx, -cy]);
}

const easeOut = (progress: number) => 1 - (1 - progress) * (1 - progress);

interface Visual {
  hidden: boolean;
  opacity: number;
  matrix: Matrix;
  clip: ShapeBounds | null;
}

/** What an effect does to its target at `progress`: `true` hides it, `false` shows it, plus a visual. */
function apply(visual: Visual, effect: AnimationSnapshot, progress: number, box: ShapeBounds, slide: { width: number; height: number }): void {
  const entering = effect.class === 'entrance';
  const name = effect.effect;
  if (effect.class !== 'entrance' && effect.class !== 'exit') {
    if (effect.class !== 'emphasis') return;
    const eased = easeOut(progress);
    switch (name) {
      case 'pulse': {
        const scale = 1 + 0.05 * Math.sin(Math.PI * progress);
        visual.matrix = multiply(about(box, 0, 0, scale, scale, 0), visual.matrix);
        break;
      }
      case 'spin': {
        const degrees = (effect.amount ?? 360) * eased * (effect.direction === 'counterClockwise' ? -1 : 1);
        visual.matrix = multiply(about(box, 0, 0, 1, 1, degrees), visual.matrix);
        break;
      }
      case 'growShrink': {
        const scale = 1 + ((effect.amount ?? 150) / 100 - 1) * eased;
        visual.matrix = multiply(about(box, 0, 0, effect.direction === 'vertical' ? 1 : scale,
          effect.direction === 'horizontal' ? 1 : scale, 0), visual.matrix);
        break;
      }
      case 'transparency':
        visual.opacity *= 1 - (effect.amount ?? 50) / 100 * progress;
        break;
    }
    return;
  }
  if (!entering && progress >= 1) {
    visual.hidden = true;
    return;
  }
  visual.hidden = false;
  if (!name || name === 'appear') {
    if (!entering) visual.hidden = true;
    return;
  }
  const shown = entering ? progress : 1 - progress;
  const eased = entering ? easeOut(progress) : 1 - easeOut(progress);
  const cx = box.x + box.width / 2;
  const cy = box.y + box.height / 2;
  switch (name) {
    case 'fade':
      visual.opacity *= shown;
      break;
    case 'fly': {
      const away = 1 - eased;
      const [dx, dy] = effect.direction === 'left' ? [(-box.width / 2 - cx) * away, 0]
        : effect.direction === 'right' ? [(slide.width + box.width / 2 - cx) * away, 0]
          : effect.direction === 'top' ? [0, (-box.height / 2 - cy) * away]
            : [0, (slide.height + box.height / 2 - cy) * away];
      visual.matrix = multiply(about(box, dx, dy, 1, 1, 0), visual.matrix);
      break;
    }
    case 'float': {
      const up = effect.direction !== 'down';
      const sign = entering === up ? 1 : -1;
      visual.opacity *= shown;
      visual.matrix = multiply(about(box, 0, sign * 0.1 * slide.height * (1 - eased), 1, 1, 0), visual.matrix);
      break;
    }
    case 'wipe': {
      const side = effect.direction ?? 'bottom';
      const clip = { x: 0, y: 0, width: slide.width, height: slide.height };
      if (side === 'bottom' || side === 'top') {
        const height = box.height * shown;
        clip.y = side === 'bottom' === entering ? box.y + box.height - height : box.y;
        clip.height = height;
      } else {
        const width = box.width * shown;
        clip.x = side === 'right' === entering ? box.x + box.width - width : box.x;
        clip.width = width;
      }
      visual.clip = clip;
      break;
    }
    case 'zoom': {
      const toward = effect.direction === 'slide' ? 1 - eased : 0;
      visual.opacity *= shown;
      visual.matrix = multiply(about(box, (slide.width / 2 - cx) * toward, (slide.height / 2 - cy) * toward,
        eased, eased, 0), visual.matrix);
      break;
    }
    case 'growTurn':
      visual.opacity *= shown;
      visual.matrix = multiply(about(box, 0, 0, eased, eased, (entering ? -90 : 90) * (1 - eased)), visual.matrix);
      break;
  }
}

/** How far an effect has played at `elapsed` of step `step`: `null` before it starts. */
function progressOf(entry: TimedEffect, step: number, elapsed: number): number | null {
  if (entry.step < step) return 1;
  if (entry.step > step || elapsed < entry.start) return null;
  if (entry.duration <= 0) return 1;
  return Math.min(1, (elapsed - entry.start) / entry.duration);
}

/**
 * The paint states of a slide `elapsed` milliseconds into step `step`: a shape or paragraph whose
 * first effect is an entrance starts hidden, every effect of an earlier step has ended, and those
 * of `step` play by the clock. An `Infinity` elapsed shows the step's end.
 */
export function paintStates(timeline: SlideTimeline, list: SlideDisplayList, step: number, elapsed: number): SlidePaintStates {
  const bounds = shapeBounds(list);
  const slide = { width: list.width, height: list.height };
  const visuals = new Map<string, Visual>();
  const key = (shapeId: string, paragraph: number | null) => paragraph === null ? shapeId : `${shapeId}\u0000${paragraph}`;
  const targets = (entry: TimedEffect): string[] => {
    if (!entry.shapeId) return [];
    if (!entry.paragraphs) return [entry.shapeId];
    const keys: string[] = [];
    for (let paragraph = entry.paragraphs[0]; paragraph <= entry.paragraphs[1]; paragraph++) keys.push(key(entry.shapeId, paragraph));
    return keys;
  };
  for (const entry of timeline.effects) {
    for (const target of targets(entry)) {
      if (visuals.has(target)) continue;
      visuals.set(target, { hidden: entry.effect.class === 'entrance', opacity: 1, matrix: IDENTITY, clip: null });
    }
  }
  for (const entry of timeline.effects) {
    const progress = progressOf(entry, step, elapsed);
    if (progress === null || !entry.shapeId) continue;
    const box = union(entry.shapeIds.map((id) => bounds.get(id))) ?? { x: 0, y: 0, width: 0, height: 0 };
    for (const target of targets(entry)) apply(visuals.get(target)!, entry.effect, progress, box, slide);
  }
  const shapes = new Map<string, ShapePaintState>();
  const paragraphs = new Map<string, Map<number, ShapePaintState>>();
  const stateOf = (visual: Visual): ShapePaintState | null => {
    if (visual.hidden) return { hidden: true };
    const identity = visual.matrix.every((value, index) => value === IDENTITY[index]);
    if (visual.opacity === 1 && identity && !visual.clip) return null;
    return { ...(visual.opacity === 1 ? {} : { opacity: visual.opacity }), ...(identity ? {} : { matrix: visual.matrix }),
      ...(visual.clip ? { clip: visual.clip } : {}) };
  };
  for (const entry of timeline.effects) {
    if (!entry.shapeId) continue;
    for (const target of targets(entry)) {
      const visual = visuals.get(target)!;
      const state = stateOf(visual);
      if (!state) continue;
      if (!entry.paragraphs) {
        for (const id of entry.shapeIds) shapes.set(id, state);
      } else {
        const paragraph = Number(target.slice(target.indexOf('\u0000') + 1));
        let byParagraph = paragraphs.get(entry.shapeId);
        if (!byParagraph) paragraphs.set(entry.shapeId, byParagraph = new Map());
        byParagraph.set(paragraph, state);
      }
    }
  }
  for (const shapeId of Object.entries(list.media ?? {})
    .filter(([, media]) => media.options.hideWhenStopped).map(([shapeId]) => shapeId)) {
    shapes.set(shapeId, { hidden: true });
  }
  return { shapes, paragraphs };
}

/** Whether a step still plays `elapsed` milliseconds after it starts. */
export function stepPlaying(timeline: SlideTimeline, step: number, elapsed: number): boolean {
  const entry = timeline.steps[step];
  return Boolean(entry) && elapsed < entry!.duration;
}
