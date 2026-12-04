import { open } from './peerlessTestHarness';
import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
const { act, waitFor } = await import('@testing-library/react');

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
