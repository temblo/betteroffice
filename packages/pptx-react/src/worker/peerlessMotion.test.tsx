import { open } from './peerlessTestHarness';
import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

async function animatedDeck() {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx',
    import.meta.url)));
  zip.file('ppt/slides/slide1.xml', await readFile(new URL('../../../../crates/pptx-parse/tests/fixtures/animated-slide.xml',
    import.meta.url), 'utf8'));
  const file = await zip.generateAsync({ type: 'uint8array' });
  const value = await open({ slideStrip: false, notes: false, file });
  await act(async () => { await value.api.commands.execute('insertSlide', { layoutPartPath: 'ppt/slideLayouts/slideLayout2.xml' }); });
  await waitFor(() => expect(value.api.view.getSnapshot().slides).toHaveLength(2));
  await act(async () => { await value.api.goToSlide(1); });
  await waitFor(() => expect(value.api.view.getSnapshot().animations).toHaveLength(6));
  return value;
}

test('the view lists the active slide effects and the commands add, change, move and remove them', async () => {
  const value = await animatedDeck();
  const { api } = value;
  const commands = api.commands;
  const slideId = api.view.getSnapshot().activeSlideId!;
  const effects = api.view.getSnapshot().animations;
  expect(effects.map((effect) => [effect.class, effect.effect ?? null, effect.trigger])).toEqual([
    ['entrance', 'fade', 'onClick'], ['entrance', 'fly', 'withPrevious'], ['entrance', 'wipe', 'afterPrevious'],
    ['emphasis', 'spin', 'onClick'], ['path', null, 'onClick'], ['exit', 'fade', 'afterPrevious']]);
  expect(await api.slideAnimations(slideId)).toEqual([...effects]);
  const badge = effects[1]!.shapeId!;
  await act(async () => { await api.selectShapes(slideId, [badge]); });
  await waitFor(() => expect(commands.getState('animation').value).toMatchObject({ id: effects[1]!.id, effect: 'fly' }));
  await act(async () => { expect(await commands.execute('animation', { durationMs: 900 })).toEqual({ ok: true, status: 'executed' }); });
  await waitFor(() => expect(api.view.getSnapshot().animations[1]!.durationMs).toBe(900));

  await act(async () => {
    expect(await commands.execute('addAnimation', { class: 'emphasis', effect: 'pulse' })).toEqual({ ok: true, status: 'executed' });
  });
  await waitFor(() => expect(api.view.getSnapshot().animations).toHaveLength(7));
  const added = api.view.getSnapshot().animations[6]!;
  expect(added).toMatchObject({ shapeId: badge, class: 'emphasis', effect: 'pulse' });
  await waitFor(() => expect(api.view.getSnapshot().selectedAnimationId).toBe(added.id));
  await act(async () => { expect((await commands.execute('moveAnimation', { index: 0 })).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().animations[0]!.id).toBe(added.id));
  await act(async () => { expect((await commands.execute('removeAnimation', null)).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().animations).toHaveLength(6));
  expect(api.view.getSnapshot().selectedAnimationId).toBeNull();

  act(() => { api.selectAnimation(effects[3]!.id); });
  await waitFor(() => expect(api.view.getSnapshot().selectedAnimationId).toBe(effects[3]!.id));
  expect(commands.getState('animation').value).toMatchObject({ effect: 'spin' });

  await act(async () => {
    expect(await commands.execute('slideTransition', { transition: { kind: 'push', direction: 'up' } }))
      .toEqual({ ok: true, status: 'executed' });
  });
  await waitFor(() => expect(commands.getState('slideTransition').value).toMatchObject({ kind: 'push', direction: 'up' }));
  await act(async () => { expect((await commands.execute('slideTransition', { transition: { kind: 'fade' }, all: true })).ok).toBe(true); });
  await waitFor(() => expect(value.client.state.slides.map((slide) => slide.transition?.kind)).toEqual(['fade', 'fade']));
});

test('a host drives the slideshow through builds and paints a slide at a step into another window', async () => {
  const value = await animatedDeck();
  const show = value.api.slideshow;
  const slideId = value.api.view.getSnapshot().activeSlideId!;
  expect(show.getSnapshot().running).toBe(false);
  expect(await show.steps(slideId)).toBe(3);
  act(() => { show.start({ slideId }); });
  await waitFor(() => expect(show.getSnapshot()).toMatchObject({ running: true, slideId, index: 0, count: 2, step: 0, steps: 3 }));
  expect(show.getSnapshot().nextSlideId).toBe(value.client.state.slides[1]!.id);
  act(() => { show.next(); });
  expect(show.getSnapshot()).toMatchObject({ slideId, step: 1, animating: true });
  act(() => { show.next(); show.next(); });
  expect(show.getSnapshot()).toMatchObject({ slideId, step: 3 });
  act(() => { show.next(); });
  expect(show.getSnapshot()).toMatchObject({ index: 1, step: 0 });
  act(() => { show.previous(); });
  expect(show.getSnapshot()).toMatchObject({ slideId, step: 3 });
  act(() => { show.goTo(slideId, 1); });
  expect(show.getSnapshot()).toMatchObject({ slideId, step: 1, animating: false });

  const { Window } = await import('happy-dom');
  const audience = new Window();
  Object.defineProperty(audience, 'devicePixelRatio', { value: 2 });
  const drawn: unknown[] = [];
  const context = spyOn(audience.HTMLCanvasElement.prototype, 'getContext').mockImplementation((() => new Proxy({}, {
    get: (_target, key) => key === 'drawImage' ? (...args: unknown[]) => drawn.push(args[0]) : () => {},
  })) as never);
  try {
    const canvas = audience.document.createElement('canvas') as unknown as HTMLCanvasElement;
    await show.paintSlide(slideId, 2, canvas, 480);
    const frame = value.list;
    expect(canvas.width).toBe(Math.ceil(frame.width * (480 / frame.width) * 2));
    expect(canvas.style.width).toBe('480px');
    expect(drawn.length).toBe(1);
  } finally {
    context.mockRestore();
    await audience.happyDOM.close();
  }
  act(() => { show.stop(); });
  expect(show.getSnapshot().running).toBe(false);
});

test('a slide read again after only a trigger, delay or order change gets the new effects', async () => {
  const value = await animatedDeck();
  const { api } = value;
  const second = value.client.state.slides[1]!.id;
  expect(api.view.getSnapshot().activeSlideId).not.toBe(second);
  const shapes = (await api.readContent({ slideIds: [second] }) as { ok: true; stories: { shapeId: string }[] }).stories
    .map((story) => story.shapeId);
  const apply = async (steps: unknown[]) => {
    const outcome = await api.applyEdits({ expectVersion: await api.version(), source: 'agent', steps: steps as never });
    expect(outcome.ok, JSON.stringify(outcome)).toBe(true);
    return outcome;
  };
  await apply([{ op: 'addAnimation', target: { slideId: second, shapeId: shapes[0] }, class: 'entrance', effect: 'fade' },
    { op: 'addAnimation', target: { slideId: second, shapeId: shapes[1] }, class: 'entrance', effect: 'zoom' }]);
  const added = await api.slideAnimations(second);
  expect(added.map((effect) => [effect.effect, effect.trigger, effect.delayMs])).toEqual([['fade', 'onClick', 0],
    ['zoom', 'onClick', 0]]);
  await apply([{ op: 'setAnimation', target: { slideId: second, animationId: added[0]!.id },
    patch: { trigger: 'afterPrevious', delayMs: 250 } }]);
  expect((await api.slideAnimations(second))[0]).toMatchObject({ trigger: 'afterPrevious', delayMs: 250 });
  await apply([{ op: 'moveAnimation', target: { slideId: second, animationId: added[1]!.id }, index: 0 }]);
  expect((await api.slideAnimations(second)).map((effect) => effect.id)).toEqual([added[1]!.id, added[0]!.id]);
  expect(await value.api.slideshow.steps(second)).toBe(1);
});

/** Records what is drawn into `canvas`; windows share the canvas prototype, so the canvas itself records. */
function recording(canvas: HTMLCanvasElement): unknown[] {
  const drawn: unknown[] = [];
  const context = new Proxy({}, { get: (_target, key) => key === 'drawImage' ? (...args: unknown[]) => drawn.push(args[0]) : () => {} });
  Object.defineProperty(canvas, 'getContext', { configurable: true, value: () => context });
  return drawn;
}

function buffers() {
  return spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation((() => new Proxy({}, {
    get: () => () => {},
  })) as never);
}

test('a host plays the show into a presenter canvas and an audience window at once', async () => {
  const value = await animatedDeck();
  const show = value.api.slideshow;
  const slideId = value.api.view.getSnapshot().activeSlideId!;
  const { Window } = await import('happy-dom');
  const audience = new Window();
  const context = buffers();
  try {
    act(() => { show.start({ slideId }); });
    const presenter = document.createElement('canvas');
    const room = audience.document.createElement('canvas') as unknown as HTMLCanvasElement;
    const presented = recording(presenter);
    const projected = recording(room);
    const detach = [show.attach(presenter, () => ({ width: 320, height: 180 })), show.attach(room, () => ({ width: 640, height: 360 }))];
    await waitFor(() => {
      expect(presented.length, 'the presenter canvas').toBeGreaterThan(0);
      expect(projected.length, 'the audience canvas').toBeGreaterThan(0);
    });
    const before = [presented.length, projected.length];
    act(() => { show.next(); });
    await waitFor(() => {
      expect(presented.length).toBeGreaterThan(before[0]!);
      expect(projected.length).toBeGreaterThan(before[1]!);
    });
    for (const stop of detach) stop();
    act(() => { show.stop(); });
  } finally {
    context.mockRestore();
    await audience.happyDOM.close();
  }
});

test('a host show opens no Present overlay, Present joins it, and closing Present stops only its own show', async () => {
  const value = await animatedDeck();
  const show = value.api.slideshow;
  const second = value.client.state.slides[1]!.id;
  act(() => { show.start({ slideId: second }); });
  expect(show.getSnapshot()).toMatchObject({ running: true, slideId: second });
  expect(value.view.queryByRole('dialog'), 'starting a show opens no overlay').toBeNull();
  const present = async () => {
    await act(async () => { fireEvent.click(value.view.getByTestId('pptx-present')); });
    return waitFor(() => value.view.getByRole('dialog'));
  };
  const close = async (dialog: HTMLElement) => {
    act(() => { fireEvent.keyDown(dialog, { key: 'Escape' }); });
    await waitFor(() => expect(value.view.queryByRole('dialog')).toBeNull());
  };
  await close(await present());
  expect(show.getSnapshot(), 'closing Present leaves the host show running').toMatchObject({ running: true, slideId: second });
  await present();
  expect(show.getSnapshot().slideId, 'Present joins the show where it is').toBe(second);
  act(() => { show.stop(); });
  await waitFor(() => expect(value.view.queryByRole('dialog'), 'a host ending the show closes Present').toBeNull());
  await close(await present());
  expect(show.getSnapshot().running, "Present's own show ends with it").toBe(false);
});

test('the slideshow ends with the editor: no timer or frame runs after it unmounts', async () => {
  const value = await animatedDeck();
  const { api } = value;
  const second = value.client.state.slides[1]!.id;
  const outcome = await api.applyEdits({ expectVersion: await api.version(), source: 'agent', steps: [
    { op: 'insertSlide', after: second },
    { op: 'setSlideTransition', target: { slideId: second }, transition: { advanceAfterMs: 100 } },
  ] as never });
  expect(outcome.ok, JSON.stringify(outcome)).toBe(true);
  await waitFor(() => expect(value.client.state.slides).toHaveLength(3));
  const show = api.slideshow;
  let calls = 0;
  show.subscribe(() => { calls++; });
  const context = buffers();
  try {
    act(() => { show.start({ slideId: second }); });
    await waitFor(() => expect(show.getSnapshot().index, 'it advances after its time').toBe(2));
    const canvas = document.createElement('canvas');
    const drawn = recording(canvas);
    show.attach(canvas, () => ({ width: 320, height: 180 }));
    act(() => { show.start({ slideId: second }); });
    await waitFor(() => expect(drawn.length).toBeGreaterThan(0));
    expect(show.getSnapshot().slideId).toBe(second);
    value.view.unmount();
    const [seen, painted] = [calls, drawn.length];
    await new Promise((resolve) => setTimeout(resolve, 400));
    expect(calls, 'no timer advanced the show').toBe(seen);
    expect(drawn.length, 'no frame painted').toBe(painted);
  } finally {
    context.mockRestore();
  }
});

test('a show stays on its slide when an earlier slide is deleted while it runs', async () => {
  const value = await animatedDeck();
  const { api } = value;
  const [first, second] = value.client.state.slides.map((slide) => slide.id);
  const outcome = await api.applyEdits({ expectVersion: await api.version(), source: 'agent',
    steps: [{ op: 'insertSlide', after: second! }] as never });
  expect(outcome.ok, JSON.stringify(outcome)).toBe(true);
  await waitFor(() => expect(value.client.state.slides).toHaveLength(3));
  const show = api.slideshow;
  act(() => { show.start({ slideId: second! }); });
  expect(show.getSnapshot()).toMatchObject({ slideId: second, index: 1, count: 3 });
  await act(async () => { await api.deleteSlides([first!]); });
  await waitFor(() => expect(show.getSnapshot()).toMatchObject({ slideId: second, index: 0, count: 2 }));
  act(() => { show.stop(); });
});
