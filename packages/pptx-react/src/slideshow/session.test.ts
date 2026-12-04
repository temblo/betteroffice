import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, spyOn, test } from 'bun:test';
import type { SlideDisplayList, SlideMotion } from '@betteroffice/pptx';
import { createSlideshowSession } from './session';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => {
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

const list: SlideDisplayList = { contractVersion: 1, width: 320, height: 180, primitives: [
  { kind: 'shape', objectId: 1, shapeId: 'card', name: 'Card', x: 10, y: 10, w: 100, h: 40, geometry: 'rect',
    path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 }, { type: 'close' }], fill: { kind: 'solid', color: '#325ee6' } },
] };

const motion: SlideMotion = { animations: [{ id: 'fade', shapeId: 'card', class: 'entrance', effect: 'fade', trigger: 'withPrevious',
  delayMs: 0, durationMs: 200 }] };

function canvases() {
  const draws: unknown[] = [];
  const alphas: number[] = [];
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation((() => new Proxy({ globalAlpha: 1 }, {
    get: (target, key) => key === 'drawImage' ? (...args: unknown[]) => draws.push(args[0])
      : key in target ? Reflect.get(target, key) : () => {},
    set: (target, key, value) => {
      if (key === 'globalAlpha') alphas.push(value as number);
      return Reflect.set(target, key, value);
    },
  })) as never);
  return { draws, alphas, restore: () => context.mockRestore() };
}

test('an animating step keeps one frame lease across its frames and lets it go when it settles', async () => {
  const recorded = canvases();
  let leases = 0;
  let released = 0;
  const session = createSlideshowSession({
    slides: () => [{ id: 'a', transition: null }],
    frame: async () => { leases++; return { frame: list, resolveImage: () => null, release: () => { released++; } }; },
    motion: async () => motion,
  });
  try {
    const canvas = document.createElement('canvas');
    session.controller.start(0);
    const detach = session.attach(canvas, () => ({ width: 640, height: 360 }));
    await new Promise((resolve) => setTimeout(resolve, 400));
    expect(session.controller.getSnapshot()).toMatchObject({ running: true, steps: 0, animating: false });
    expect(recorded.alphas.some((alpha) => alpha > 0 && alpha < 1), 'the fade painted part way').toBe(true);
    expect(leases, 'one lease to read the effects, one held while they play, one for the settled frame').toBeLessThanOrEqual(3);
    expect(released).toBe(leases);
    expect(canvas.width).toBe(640);
    detach();
  } finally {
    session.dispose();
    recorded.restore();
  }
});

test('a still paints at the pixel ratio of the canvas window', async () => {
  const recorded = canvases();
  const session = createSlideshowSession({
    slides: () => [{ id: 'a', transition: null }],
    frame: async () => ({ frame: list, resolveImage: () => null, release: () => {} }),
    motion: async () => motion,
  });
  try {
    const canvas = document.createElement('canvas');
    const view = canvas.ownerDocument.defaultView!;
    const original = Object.getOwnPropertyDescriptor(view, 'devicePixelRatio');
    Object.defineProperty(view, 'devicePixelRatio', { configurable: true, value: 3 });
    try {
      await session.paintStill(0, 0, canvas, 160);
      expect([canvas.width, canvas.height]).toEqual([480, 270]);
      expect(canvas.style.width).toBe('160px');
    } finally {
      if (original) Object.defineProperty(view, 'devicePixelRatio', original);
      else Reflect.deleteProperty(view, 'devicePixelRatio');
    }
  } finally {
    session.dispose();
    recorded.restore();
  }
});
