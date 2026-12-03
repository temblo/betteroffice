import { expect, test } from 'bun:test';
import { act, fireEvent, waitFor } from '@testing-library/react';
import type { ShapeSnapshot } from '@betteroffice/pptx';
import type { PresentationCommandObjectSelection } from '@betteroffice/pptx/worker';
import { open } from './peerlessTestHarness';

type Opened = Awaited<ReturnType<typeof open>>;

const EMU_PER_PIXEL = 9525;

async function shapes(value: Opened): Promise<ShapeSnapshot[]> {
  const access = await value.api.handleAsync();
  return (await access.snapshot()).slides[0]!.shapes;
}

function selected(value: Opened): string[] {
  const selection = value.client.state.selection as PresentationCommandObjectSelection | null;
  return selection?.kind === 'object' ? selection.members?.map((member) => member.shapeId) ?? [selection.shapeId] : [];
}

async function press(value: Opened, x: number, y: number, init: Record<string, unknown> = {}, to?: { x: number; y: number }) {
  await act(async () => {
    fireEvent.pointerDown(value.canvas, { ...value.point(x, y), ...init });
    if (to) fireEvent.pointerMove(value.stage, { ...value.point(to.x, to.y), ...init });
    fireEvent.pointerUp(value.stage, { ...value.point(to?.x ?? x, to?.y ?? y), ...init });
    await value.api.flushPendingInput();
  });
}

async function insertRectangles(value: Opened): Promise<[string, string]> {
  for (const [x, y] of [[320, 400], [800, 420]] as const) {
    await act(async () => { await value.api.commands.execute('tool', { value: 'shape:rect' }); });
    await press(value, x, y);
  }
  const list = await shapes(value);
  expect(list).toHaveLength(3);
  return [list[1]!.id, list[2]!.id];
}

test('shift click, dragging several shapes, escape, marquee and select all', async () => {
  const value = await open();
  const [left, right] = await insertRectangles(value);
  expect(selected(value)).toEqual([right]);
  await press(value, 320, 400, { shiftKey: true });
  await waitFor(() => expect(selected(value)).toEqual([right, left]));
  expect(value.api.view.getSnapshot().selection).toEqual({ kind: 'shapes', slideId: value.client.state.activeSlideId!,
    shapeIds: [right, left] });
  expect(value.view.getAllByTestId('pptx-shape-selection')).toHaveLength(2);
  expect(parseFloat(value.view.getByTestId('pptx-selection-bounds').style.left)).toBe(Math.min(
    ...value.view.getAllByTestId('pptx-shape-selection').map((outline) => parseFloat(outline.style.left))));
  const before = await shapes(value);
  await press(value, 320, 400, {}, { x: 370, y: 430 });
  await waitFor(async () => expect((await shapes(value))[1]!.x).toBe(before[1]!.x + 50 * EMU_PER_PIXEL));
  const after = await shapes(value);
  expect(after[2]!.y).toBe(before[2]!.y + 30 * EMU_PER_PIXEL);
  await act(async () => { await value.api.commands.execute('undo', null); });
  expect((await shapes(value))[1]!.x).toBe(before[1]!.x);
  expect((await shapes(value))[2]!.x).toBe(before[2]!.x);

  await act(async () => {
    fireEvent.keyDown(value.stage, { key: 'Escape' });
    await value.api.flushPendingInput();
  });
  await waitFor(() => expect(value.client.state.selection).toBeNull());

  await press(value, 190, 300, {}, { x: 930, y: 530 });
  await waitFor(() => expect(selected(value)).toEqual([left, right]));
  await act(async () => {
    fireEvent.keyDown(value.stage, { key: 'a', ctrlKey: true });
    await value.api.flushPendingInput();
  });
  await waitFor(() => expect(selected(value)).toHaveLength(3));
  await act(async () => {
    fireEvent.keyDown(value.stage, { key: 'ArrowRight' });
    await value.api.flushPendingInput();
  });
  await waitFor(async () => expect((await shapes(value))[0]!.x).toBe(100_000 + 91_440));
});

test('commands group, turn, flip, ungroup, duplicate and delete the selection', async () => {
  const value = await open();
  const [left, right] = await insertRectangles(value);
  await act(async () => { await value.api.selectShapes(value.client.state.activeSlideId!, [left, right]); });
  expect(value.api.commands.getState('group').enabled).toBe(true);
  expect(value.api.commands.getState('ungroup')).toMatchObject({ enabled: false, disabledReason: { code: 'group-required' } });
  await act(async () => { expect(await value.api.commands.execute('group', null)).toMatchObject({ ok: true }); });
  const group = (await shapes(value))[1]!;
  expect(group.kind).toBe('group');
  expect(selected(value)).toEqual([group.id]);
  await act(async () => { expect(await value.api.commands.execute('rotate', { by: 90 })).toMatchObject({ ok: true }); });
  await act(async () => { expect(await value.api.commands.execute('flip', { axis: 'horizontal' })).toMatchObject({ ok: true }); });
  expect((await shapes(value))[1]).toMatchObject({ rotationDeg: 270, flipH: true });
  expect(value.api.commands.getState('rotate').value).toBe(270);
  await act(async () => { expect(await value.api.commands.execute('ungroup', null)).toMatchObject({ ok: true }); });
  expect(selected(value)).toEqual([left, right]);
  expect((await shapes(value)).map((shape) => [shape.rotationDeg, shape.flipH])).toEqual([[0, false], [270, true], [270, true]]);
  await act(async () => { expect(await value.api.commands.execute('align', { value: 'alignTop' })).toMatchObject({ ok: true }); });
  await act(async () => { expect(await value.api.commands.execute('duplicate', null)).toMatchObject({ ok: true }); });
  expect(await shapes(value)).toHaveLength(5);
  expect(selected(value)).toHaveLength(2);
  await act(async () => { expect(await value.api.commands.execute('deleteObject', null)).toMatchObject({ ok: true }); });
  expect(await shapes(value)).toHaveLength(3);
  await act(async () => {
    expect(await value.api.commands.execute('shapeGeometry', { width: 100, lockAspect: true })).toMatchObject({ ok: false });
  });
  await act(async () => { await value.api.selectShapes(value.client.state.activeSlideId!, [left]); });
  await act(async () => { expect(await value.api.commands.execute('shapeGeometry', { x: 10, width: 100 })).toMatchObject({ ok: true }); });
  expect((await shapes(value)).find((shape) => shape.id === left)).toMatchObject({ x: 127_000, width: 1_270_000 });
});

test('the rotation handle turns a shape and Shift keeps 15 degree steps', async () => {
  const value = await open();
  const [, right] = await insertRectangles(value);
  expect(selected(value)).toEqual([right]);
  const shape = (await shapes(value))[2]!;
  const center = { x: (shape.x + shape.width / 2) / EMU_PER_PIXEL, y: (shape.y + shape.height / 2) / EMU_PER_PIXEL };
  const handle = value.view.getByTestId('pptx-rotate');
  await act(async () => {
    fireEvent.pointerDown(handle, value.point(center.x, center.y - 80));
    fireEvent.pointerMove(value.stage, { ...value.point(center.x + 100, center.y + 8), shiftKey: true });
    fireEvent.pointerUp(value.stage, { ...value.point(center.x + 100, center.y + 8), shiftKey: true });
    await value.api.flushPendingInput();
  });
  await waitFor(async () => expect((await shapes(value))[2]!.rotationDeg).toBe(90));
  await waitFor(() => expect(value.view.getByTestId('pptx-shape-frame').style.transform).toBe('rotate(90deg)'));
  expect(value.view.getAllByTestId(/pptx-resize-/)).toHaveLength(8);
});

test('the line tool draws a line that Shift keeps level', async () => {
  const value = await open();
  await act(async () => { await value.api.commands.execute('tool', { value: 'line' }); });
  act(() => {
    fireEvent.pointerDown(value.canvas, value.point(100, 480));
    fireEvent.pointerMove(value.stage, { ...value.point(300, 470), shiftKey: true });
  });
  expect(value.view.getByTestId('pptx-line-preview')).toBeTruthy();
  await act(async () => {
    fireEvent.pointerUp(value.stage, { ...value.point(300, 470), shiftKey: true });
    await value.api.flushPendingInput();
  });
  await waitFor(async () => expect(await shapes(value)).toHaveLength(2));
  const line = (await shapes(value))[1]!;
  expect(line).toMatchObject({ geometry: 'line', height: 0, flipH: false });
  expect(line.width).toBeGreaterThan(190 * EMU_PER_PIXEL);
  await waitFor(() => expect(value.view.getByTestId('pptx-line-end')).toBeTruthy());
  expect(value.api.commands.getState('shapeArrows').enabled).toBe(true);
  await act(async () => {
    expect(await value.api.commands.execute('shapeArrows', { value: { start: 'none', end: 'triangle' } })).toMatchObject({ ok: true });
    expect(await value.api.commands.execute('shapeStrokeDash', { dash: 'sysDot' })).toMatchObject({ ok: true });
  });
  expect((await shapes(value))[1]!.outline).toMatchObject({ style: 'sysDot', tailEnd: { type: 'triangle' } });
  const start = { x: line.x / EMU_PER_PIXEL, y: line.y / EMU_PER_PIXEL };
  const end = { x: (line.x + line.width) / EMU_PER_PIXEL, y: start.y };
  await act(async () => {
    fireEvent.pointerDown(value.view.getByTestId('pptx-line-end'), value.point(end.x, end.y));
    fireEvent.pointerMove(value.stage, value.point(start.x - 50, start.y + 100));
    fireEvent.pointerUp(value.stage, value.point(start.x - 50, start.y + 100));
    await value.api.flushPendingInput();
  });
  await waitFor(async () => expect((await shapes(value))[1]!.flipH).toBe(true));
  const moved = (await shapes(value))[1]!;
  expect(moved).toMatchObject({ x: line.x - 50 * EMU_PER_PIXEL, y: line.y, width: 50 * EMU_PER_PIXEL,
    height: 100 * EMU_PER_PIXEL, flipV: false, rotationDeg: 0 });
});
