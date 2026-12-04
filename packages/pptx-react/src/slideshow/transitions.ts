import { TRANSITION_DIRECTIONS } from '@betteroffice/pptx';
import type { SlideTransition } from '@betteroffice/pptx';

/** A transition the slideshow plays as it is: a modeled kind with a duration, or a cut. */
export function playedTransition(transition: SlideTransition | null | undefined): SlideTransition | null {
  if (!transition || !Object.hasOwn(TRANSITION_DIRECTIONS, transition.kind)) return null;
  if (transition.kind === 'none' || transition.kind === 'cut' && !transition.throughBlack) return null;
  return transition.durationMs > 0 ? transition : null;
}

const VECTORS: Record<string, [number, number]> = {
  left: [-1, 0], right: [1, 0], up: [0, -1], down: [0, 1],
  leftUp: [-1, -1], rightUp: [1, -1], leftDown: [-1, 1], rightDown: [1, 1],
};

type Image = CanvasImageSource;

function ease(progress: number): number {
  return progress < 0.5 ? 2 * progress * progress : 1 - (-2 * progress + 2) ** 2 / 2;
}

function draw(ctx: CanvasRenderingContext2D, image: Image | null, width: number, height: number,
  options: { x?: number; y?: number; alpha?: number; scale?: number; clips?: [number, number, number, number][] } = {}): void {
  if (!image) return;
  ctx.save();
  if (options.clips) {
    ctx.beginPath();
    for (const [x, y, w, h] of options.clips) ctx.rect(x, y, w, h);
    ctx.clip();
  }
  ctx.globalAlpha = Math.max(0, Math.min(1, options.alpha ?? 1));
  const scale = options.scale ?? 1;
  const x = (options.x ?? 0) + width * (1 - scale) / 2;
  const y = (options.y ?? 0) + height * (1 - scale) / 2;
  ctx.drawImage(image, x, y, width * scale, height * scale);
  ctx.restore();
}

function black(ctx: CanvasRenderingContext2D, width: number, height: number): void {
  ctx.save();
  ctx.fillStyle = '#000000';
  ctx.fillRect(0, 0, width, height);
  ctx.restore();
}

/**
 * Paints `progress` of a transition from `from` to `to` into a `width` by `height` canvas; `from`
 * is `null` at the start of a show, which comes out of black.
 */
export function paintTransition(ctx: CanvasRenderingContext2D, from: Image | null, to: Image,
  transition: SlideTransition, progress: number, width: number, height: number): void {
  const p = Math.max(0, Math.min(1, progress));
  const eased = ease(p);
  const direction = transition.direction ??
    (Object.hasOwn(TRANSITION_DIRECTIONS, transition.kind) ? TRANSITION_DIRECTIONS[transition.kind]![0] : undefined) ?? 'left';
  const [vx, vy] = Object.hasOwn(VECTORS, direction) ? VECTORS[direction]! : [-1, 0];
  ctx.clearRect(0, 0, width, height);
  black(ctx, width, height);
  switch (transition.kind) {
    case 'cut':
      if (p < 0.5) draw(ctx, from, width, height);
      else draw(ctx, to, width, height);
      if (transition.throughBlack && p > 0.25 && p < 0.75) black(ctx, width, height);
      return;
    case 'fade':
      if (transition.throughBlack) {
        if (p < 0.5) draw(ctx, from, width, height, { alpha: 1 - p * 2 });
        else draw(ctx, to, width, height, { alpha: (p - 0.5) * 2 });
        return;
      }
      draw(ctx, from, width, height);
      draw(ctx, to, width, height, { alpha: p });
      return;
    case 'push':
      draw(ctx, from, width, height, { x: vx * eased * width, y: vy * eased * height });
      draw(ctx, to, width, height, { x: -vx * (1 - eased) * width, y: -vy * (1 - eased) * height });
      return;
    case 'cover':
      draw(ctx, from, width, height);
      draw(ctx, to, width, height, { x: -vx * (1 - eased) * width, y: -vy * (1 - eased) * height });
      return;
    case 'uncover':
      draw(ctx, to, width, height);
      draw(ctx, from, width, height, { x: vx * eased * width, y: vy * eased * height });
      return;
    case 'wipe': {
      draw(ctx, from, width, height);
      const clip: [number, number, number, number] = direction === 'left' ? [width * (1 - p), 0, width * p, height]
        : direction === 'right' ? [0, 0, width * p, height]
          : direction === 'up' ? [0, height * (1 - p), width, height * p] : [0, 0, width, height * p];
      draw(ctx, to, width, height, { clips: [clip] });
      return;
    }
    case 'split': {
      draw(ctx, from, width, height);
      const vertical = direction.startsWith('vertical');
      const inward = direction.endsWith('In');
      const span = vertical ? width : height;
      const clips: [number, number, number, number][] = inward
        ? [[0, 0, span * p / 2, 0], [span * (1 - p / 2), 0, span * p / 2, 0]]
        : [[span * (1 - p) / 2, 0, span * p, 0]];
      draw(ctx, to, width, height, { clips: clips.map(([start, , size]) =>
        vertical ? [start, 0, size, height] : [0, start, width, size]) });
      return;
    }
    case 'reveal': {
      const shift = (direction === 'right' ? 1 : -1) * width * 0.3;
      if (transition.throughBlack) {
        if (p < 0.5) draw(ctx, from, width, height, { alpha: 1 - p * 2, x: shift * p * 2 });
        else draw(ctx, to, width, height, { alpha: (p - 0.5) * 2 });
        return;
      }
      draw(ctx, to, width, height);
      draw(ctx, from, width, height, { alpha: 1 - eased, x: shift * eased });
      return;
    }
    case 'zoom':
      draw(ctx, from, width, height);
      draw(ctx, to, width, height, { alpha: p, scale: direction === 'out' ? 1.5 - 0.5 * eased : 0.3 + 0.7 * eased });
      return;
    default:
      draw(ctx, to, width, height);
  }
}
