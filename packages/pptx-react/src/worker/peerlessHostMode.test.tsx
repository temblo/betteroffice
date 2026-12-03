import { open } from './peerlessTestHarness';
import { expect, mock, test } from 'bun:test';
import type { PptxPresenceCursor, PptxPresencePeer } from '@betteroffice/pptx';
import type { PptxContextMenuEvent } from '../PptxEditor';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

function fakePresence() {
  const listeners = new Set<(value: readonly PptxPresencePeer[]) => void>();
  const presence = { peers: [] as readonly PptxPresencePeer[], setCursor: mock((_value: PptxPresenceCursor | null) => {}),
    onPresence(listener: (value: readonly PptxPresencePeer[]) => void) {
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    } };
  const publish = (peers: readonly PptxPresencePeer[]) => act(() => { for (const listener of listeners) listener(peers); });
  return { presence, publish, listeners };
}

function remote(slideId: string, shapeId: string): PptxPresencePeer {
  return { state: { clientId: 3001, clock: 1, user: { name: 'Remote', color: '#123456' }, cursor: { slideId, shapeId } },
    lastSeen: 1, cursorMovedAt: 1 };
}

test('the built-in strip, notes and names over the slide show by default', async () => {
  const { presence, publish } = fakePresence();
  const value = await open({ collaboration: { clientId: 3000, presence } });
  publish([remote(value.client.state.activeSlideId!, value.box.shapeId!)]);
  expect(value.view.container.querySelector('[data-pptx-slide-strip]')).not.toBeNull();
  expect(value.view.getByTestId('pptx-notes-textarea')).toBeTruthy();
  expect(value.view.getByLabelText('Collaborators').textContent).toContain('Remote');
  expect(value.view.getByTestId('pptx-remote-shape')).toBeTruthy();
});

test('slideStrip, notes and presenceList set to false leave only the stage and the peer outlines', async () => {
  const { presence, publish } = fakePresence();
  const value = await open({ slideStrip: false, notes: false, presenceList: false,
    collaboration: { clientId: 3000, presence } });
  publish([remote(value.client.state.activeSlideId!, value.box.shapeId!)]);
  expect(value.view.container.querySelector('[data-pptx-slide-strip]')).toBeNull();
  expect(value.view.queryByTestId('pptx-notes-textarea')).toBeNull();
  expect(value.view.queryByLabelText('Collaborators')).toBeNull();
  expect(value.view.getByTestId('pptx-remote-shape')).toBeTruthy();
  expect(presence.setCursor).toHaveBeenCalled();
});

test('slideStrip={false} also removes the strip from the compact layout', async () => {
  for (const slideStrip of [undefined, false]) {
    Object.defineProperty(HTMLElement.prototype, 'clientWidth', { configurable: true, get() { return 500; } });
    const value = await open({ slideStrip });
    await waitFor(() => expect(value.view.container.querySelector('[data-pptx-compact]')).not.toBeNull());
    expect(Boolean(value.view.container.querySelector('[data-pptx-slide-strip]'))).toBe(slideStrip === undefined);
    value.view.unmount();
  }
});

test('without onContextMenu a right click still opens the built-in menu', async () => {
  const value = await open();
  const click = { ...value.point(), button: 2, buttons: 2 };
  act(() => {
    fireEvent.pointerDown(value.canvas, click);
    fireEvent.contextMenu(value.canvas, click);
  });
  await waitFor(() => expect(document.querySelector('[role="menu"]')).not.toBeNull());
});

test('onContextMenu replaces the menus after selecting the target the way they do', async () => {
  const events: PptxContextMenuEvent[] = [];
  const value = await open({ onContextMenu: (event) => { events.push(event); } });
  const slideId = value.client.state.activeSlideId!;
  const shapeId = value.box.shapeId!;
  const rightClick = (target: Element, x: number, y: number) => {
    const point = { ...value.point(x, y), button: 2, buttons: 2 };
    let shown = true;
    act(() => {
      fireEvent.pointerDown(target, point);
      shown = fireEvent.contextMenu(target, point);
      fireEvent.pointerUp(value.stage, { ...point, buttons: 0 });
    });
    return shown;
  };

  expect(rightClick(value.canvas, value.box.x + 1, value.box.y + value.box.h / 2)).toBe(false);
  expect(events[events.length - 1]).toEqual({ clientX: value.box.x + 1, clientY: value.box.y + value.box.h / 2, pointerType: 'mouse',
    target: { kind: 'shape', slideId, shapeIds: [shapeId] } });
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ kind: 'object', shapeId }));

  const line = value.box.lines[0]!;
  expect(rightClick(value.canvas, line.caretStops[2]!.x, line.y + line.height / 2)).toBe(false);
  expect(events[events.length - 1]?.target).toEqual({ kind: 'text', slideId, shapeId });
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ shapeId, anchor: 2, focus: 2 }));

  expect(rightClick(value.canvas, value.list.width - 2, value.list.height - 2)).toBe(false);
  expect(events[events.length - 1]?.target).toEqual({ kind: 'empty', slideId });
  await waitFor(() => expect(value.client.state.selection).toBeNull());

  expect(rightClick(value.stage, value.list.width + 20, 10)).toBe(false);
  expect(events[events.length - 1]?.target).toEqual({ kind: 'empty', slideId });

  act(() => { fireEvent.keyDown(value.stage, { key: 'F10', shiftKey: true }); });
  expect(events[events.length - 1]).toMatchObject({ pointerType: 'keyboard', target: { kind: 'empty', slideId } });
  await value.select();
  act(() => { fireEvent.keyDown(value.stage, { key: 'ContextMenu' }); });
  expect(events[events.length - 1]).toMatchObject({ pointerType: 'keyboard', target: { kind: 'shape', slideId, shapeIds: [shapeId] } });

  const thumbnail = value.view.container.querySelector('[data-pptx-slide-strip] button[data-slide-id]')!;
  const count = events.length;
  act(() => { fireEvent.contextMenu(thumbnail, { button: 2, clientX: 5, clientY: 5 }); });
  expect(events).toHaveLength(count);
  await new Promise((resolve) => setTimeout(resolve, 50));
  expect(document.querySelector('[role="menu"]')).toBeNull();
});

test('a long touch press asks the host for a menu once, and a moving touch does not', async () => {
  const onContextMenu = mock((_event: PptxContextMenuEvent) => {});
  const value = await open({ onContextMenu });
  const touch = (x: number, y: number) => ({ ...value.point(x, y), pointerId: 21, pointerType: 'touch', buttons: 1 });
  const at = touch(value.box.x + 1, value.box.y + value.box.h / 2);
  act(() => {
    fireEvent.pointerDown(value.canvas, at);
    fireEvent.pointerMove(value.stage, touch(at.clientX + 12, at.clientY));
  });
  await new Promise((resolve) => setTimeout(resolve, 650));
  act(() => { fireEvent.pointerUp(value.stage, { ...at, buttons: 0 }); });
  expect(onContextMenu).not.toHaveBeenCalled();

  act(() => { fireEvent.pointerDown(value.canvas, at); });
  await waitFor(() => expect(onContextMenu).toHaveBeenCalledTimes(1), { timeout: 2000 });
  expect(onContextMenu.mock.calls[0]![0]).toMatchObject({ pointerType: 'touch', clientX: at.clientX, clientY: at.clientY,
    target: { kind: 'shape', shapeIds: [value.box.shapeId] } });
  let shown = true;
  act(() => {
    shown = fireEvent.contextMenu(value.canvas, { ...at, button: 0 });
    fireEvent.pointerUp(value.stage, { ...at, buttons: 0 });
  });
  expect(shown).toBe(false);
  expect(onContextMenu).toHaveBeenCalledTimes(1);
  expect(document.querySelector('[role="menu"]')).toBeNull();
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ kind: 'object', shapeId: value.box.shapeId }));
});

test('a browser long press during a held touch reports a touch menu at the press', async () => {
  const onContextMenu = mock((_event: PptxContextMenuEvent) => {});
  const value = await open({ onContextMenu });
  const at = { ...value.point(), pointerId: 22, pointerType: 'touch', buttons: 1 };
  let shown = true;
  act(() => {
    fireEvent.pointerDown(value.canvas, at);
    shown = fireEvent.contextMenu(value.canvas, { clientX: at.clientX + 3, clientY: at.clientY, button: 0 });
  });
  expect(shown).toBe(false);
  expect(onContextMenu).toHaveBeenCalledTimes(1);
  expect(onContextMenu.mock.calls[0]![0]).toMatchObject({ pointerType: 'touch', clientX: at.clientX });
  await new Promise((resolve) => setTimeout(resolve, 650));
  act(() => { fireEvent.pointerUp(value.stage, { ...at, buttons: 0 }); });
  expect(onContextMenu).toHaveBeenCalledTimes(1);
});

test('the view snapshot keeps its identity until the deck, the selection or the notes change', async () => {
  const value = await open({ slideStrip: false });
  const view = value.api.view;
  const [first, second] = value.client.state.slides.map((slide) => slide.id) as [string, string];
  const initial = view.getSnapshot();
  expect(initial).toMatchObject({ readOnly: false, activeSlideId: first, selection: { kind: 'none' }, notes: '', peers: [] });
  expect(initial.slides.map((slide) => [slide.id, slide.index, slide.hidden])).toEqual([[first, 0, false], [second, 1, false]]);
  expect(Object.isFrozen(initial) && Object.isFrozen(initial.slides) && Object.isFrozen(initial.slides[0])).toBe(true);
  expect(initial.slides[0]!.revision).toBeGreaterThan(0);
  await act(async () => { await value.api.flushPendingInput(); });
  await waitFor(() => expect(view.getSnapshot().slides[1]!.revision).toBeGreaterThan(0));
  const settled = view.getSnapshot();
  await act(async () => { await value.api.flushPendingInput(); });
  expect(view.getSnapshot()).toBe(settled);

  const listener = mock(() => {});
  const off = view.subscribe(listener);
  let copies: string[] = [];
  await act(async () => { copies = await value.api.duplicateSlides([first]); });
  await waitFor(() => expect(listener).toHaveBeenCalled());
  const inserted = view.getSnapshot();
  expect(inserted).not.toBe(settled);
  expect(inserted.slides.map((slide) => slide.id)).toEqual([first, copies[0], second]);
  expect(inserted.activeSlideId).toBe(copies[0]!);

  await act(async () => { await value.api.selectShapes(first, [value.box.shapeId!]); });
  await waitFor(() => expect(view.getSnapshot().selection).toEqual({ kind: 'shapes', slideId: first, shapeIds: [value.box.shapeId!] }));
  expect(view.getSnapshot().activeSlideId).toBe(first);
  const selected = view.getSnapshot();
  expect(selected.slides).toBe(view.getSnapshot().slides);

  await act(async () => { await value.api.setSlideNotes(first, 'Speaker notes'); });
  await waitFor(() => expect(view.getSnapshot().notes).toBe('Speaker notes'));

  await act(async () => { await value.api.deleteSlides(copies); });
  await waitFor(() => expect(view.getSnapshot().slides.map((slide) => slide.id)).toEqual([first, second]));
  await act(async () => { await value.api.selectShapes(first, []); });
  await waitFor(() => expect(view.getSnapshot().selection).toEqual({ kind: 'none' }));
  off();
});

test('a slide revision grows once its edits settle and reports peers', async () => {
  const { presence, publish } = fakePresence();
  const value = await open({ slideStrip: false, collaboration: { clientId: 3100, presence } });
  const view = value.api.view;
  const first = value.client.state.activeSlideId!;
  const before = view.getSnapshot().slides[0]!.revision;
  await act(async () => {
    const access = await value.api.handleAsync();
    await access.setShapeFill(first, value.box.shapeId!, '#ff0000');
  });
  await waitFor(() => expect(view.getSnapshot().slides[0]!.revision).toBeGreaterThan(before), { timeout: 3000 });
  publish([remote(first, value.box.shapeId!)]);
  await waitFor(() => expect(view.getSnapshot().peers).toEqual([{ clientId: 3001, name: 'Remote', color: '#123456',
    slideId: first, shapeId: value.box.shapeId! }]));
});

test('paintThumbnail paints any slide at the width asked and skips deleted slides', async () => {
  const value = await open({ slideStrip: false });
  const [, second] = value.client.state.slides.map((slide) => slide.id) as [string, string];
  const canvas = document.createElement('canvas');
  await act(async () => { await value.api.paintThumbnail(second, canvas, 120); });
  expect(canvas.style.width).toBe('120px');
  expect(canvas.style.height).toBe(`${value.list.height * 120 / value.list.width}px`);
  expect(canvas.width).toBe(120);

  const replaced = document.createElement('canvas');
  await act(async () => {
    await Promise.all([value.api.paintThumbnail(second, replaced, 80), value.api.paintThumbnail(second, replaced, 160)]);
  });
  expect(replaced.style.width).toBe('160px');

  const missing = document.createElement('canvas');
  await act(async () => { await value.api.paintThumbnail('missing', missing, 100); });
  expect(missing.style.width).toBe('');
  await expect(value.api.paintThumbnail(second, canvas, 0)).rejects.toBeInstanceOf(PptxCommandAdmissionError);
});

test('slide groups change the deck in one command and leave in one undo', async () => {
  const value = await open({ slideStrip: false });
  const view = value.api.view;
  const [first, second] = value.client.state.slides.map((slide) => slide.id) as [string, string];
  const invokes = () => value.commands.filter((command) => command.kind === 'invoke').length;
  const ids = () => view.getSnapshot().slides.map((slide) => slide.id);
  const undo = async () => { await act(async () => { await value.api.commands.execute('undo', null); }); };

  let copies: string[] = [];
  let before = invokes();
  await act(async () => { copies = await value.api.duplicateSlides([second, first]); });
  expect(invokes() - before).toBe(1);
  await waitFor(() => expect(ids()).toEqual([first, second, ...copies]));
  await undo();
  await waitFor(() => expect(ids()).toEqual([first, second]));
  await act(async () => { await value.api.commands.execute('redo', null); });
  await waitFor(() => expect(ids()).toEqual([first, second, ...copies]));

  before = invokes();
  await act(async () => { await value.api.moveSlides([copies[1]!, first], 1); });
  expect(invokes() - before).toBe(1);
  await waitFor(() => expect(ids()).toEqual([second, first, copies[1], copies[0]]));
  await undo();
  await waitFor(() => expect(ids()).toEqual([first, second, ...copies]));

  await act(async () => { await value.api.deleteSlides([first, copies[0]!]); });
  await waitFor(() => expect(ids()).toEqual([second, copies[1]]));
  await undo();
  await waitFor(() => expect(ids()).toEqual([first, second, ...copies]));

  await expect(value.api.moveSlides([first], 9)).rejects.toBeInstanceOf(PptxCommandAdmissionError);
  await expect(value.api.deleteSlides([first, first])).rejects.toBeInstanceOf(PptxCommandAdmissionError);
  await expect(value.api.selectShapes(first, [value.box.shapeId!, 'other'])).rejects.toBeInstanceOf(PptxCommandAdmissionError);
});

test('a read-only editor keeps the view, thumbnails and selection while its mutations reject', async () => {
  const value = await open({ readOnly: true, slideStrip: false });
  const view = value.api.view;
  const [first, second] = value.client.state.slides.map((slide) => slide.id) as [string, string];
  await waitFor(() => expect(view.getSnapshot().readOnly).toBe(true));
  expect(view.getSnapshot().slides).toHaveLength(2);
  const canvas = document.createElement('canvas');
  await act(async () => { await value.api.paintThumbnail(second, canvas, 64); });
  expect(canvas.style.width).toBe('64px');
  const content = await value.api.readContent();
  const shapeId = content.ok ? content.stories.find((story) => story.slideId === second)!.shapeId : '';
  await act(async () => { await value.api.selectShapes(second, [shapeId]); });
  await waitFor(() => expect(view.getSnapshot()).toMatchObject({ activeSlideId: second,
    selection: { kind: 'shapes', slideId: second, shapeIds: [shapeId] } }));
  await expect(value.api.selectShapes(first, ['missing'])).rejects.toBeInstanceOf(PptxCommandAdmissionError);
  for (const mutation of [() => value.api.moveSlides([second], 0), () => value.api.duplicateSlides([first]),
    () => value.api.deleteSlides([first]), () => value.api.setSlideNotes(first, 'x')]) {
    await expect(mutation()).rejects.toThrow();
  }
  expect(view.getSnapshot().slides.map((slide) => slide.id)).toEqual([first, second]);
});
