import { expect, spyOn, test } from 'bun:test';
import { act, fireEvent, waitFor } from '@testing-library/react';
import type { ShapeSnapshot, SlidePrimitive } from '@betteroffice/pptx';
import { decodeCommandDisplayList } from '@betteroffice/pptx/worker';
import { open } from './peerlessTestHarness';
import { peerlessImagePreparation } from './usePeerlessInsertion';

type Opened = Awaited<ReturnType<typeof open>>;

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=';

async function shapes(value: Opened): Promise<ShapeSnapshot[]> {
  const access = await value.api.handleAsync();
  return (await access.snapshot()).slides[0]!.shapes;
}

async function key(value: Opened, init: Record<string, unknown>) {
  await act(async () => {
    fireEvent.keyDown(value.stage, init);
    await value.api.flushPendingInput();
  });
}

async function insertPicture(value: Opened): Promise<ShapeSnapshot> {
  const bytes = Uint8Array.from(Buffer.from(PNG, 'base64')).buffer;
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockResolvedValue({ bytes, contentType: 'image/png', width: 400, height: 200 });
  try {
    await act(async () => { await value.api.commands.execute('insertImage', null); });
    fireEvent.change(value.view.getByLabelText('Insert picture'), { target: { files: [new File([bytes], 'photo.png', { type: 'image/png' })] } });
    await waitFor(() => expect(value.commands.filter((command) => command.kind === 'insertPicture')).toHaveLength(1));
    await act(async () => { await value.api.flushPendingInput(); });
  } finally { prepare.mockRestore(); }
  await waitFor(() => expect(value.client.state.selection?.kind).toBe('object'));
  return (await shapes(value)).find((shape) => shape.kind === 'picture')!;
}

function invoked(value: Opened, method: string): unknown[][] {
  return value.commands.filter((command) => command.kind === 'invoke' && command.payload.method === method)
    .map((command) => (command.payload as { args: unknown[] }).args);
}

test('crop mode drags an edge, Enter applies the crop and Escape leaves the picture as it was', async () => {
  const value = await open();
  const picture = await insertPicture(value);
  expect(value.api.commands.getState('cropPicture', null)).toMatchObject({ enabled: true });
  expect(value.api.commands.getState('cropPicture', undefined).value).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
  await act(async () => { expect(await value.api.commands.execute('cropPicture', null)).toEqual({ ok: true, status: 'opened' }); });
  const overlay = await waitFor(() => value.view.getByTestId('pptx-crop'));
  expect(value.view.getAllByTestId(/pptx-crop-(n|s|e|w|ne|nw|se|sw)$/)).toHaveLength(8);
  expect(value.view.queryAllByTestId(/pptx-resize-/)).toHaveLength(0);
  const width = parseFloat(overlay.style.width);
  const handle = value.view.getByTestId('pptx-crop-w');
  const kept = () => value.view.getByTestId('pptx-crop-kept');
  await act(async () => {
    fireEvent.pointerDown(handle, { clientX: 0, clientY: 0, pointerId: 9, button: 0 });
    fireEvent.pointerMove(handle, { clientX: width / 4, clientY: 0, pointerId: 9 });
    fireEvent.pointerUp(handle, { clientX: width / 4, clientY: 0, pointerId: 9 });
  });
  expect(parseFloat(kept().style.left)).toBeCloseTo(width / 4, 3);
  await key(value, { key: 'Enter' });
  await waitFor(() => expect(value.view.queryByTestId('pptx-crop')).toBeNull());
  await waitFor(() => expect(invoked(value, 'setPictureCrop')).toHaveLength(1));
  const crop = invoked(value, 'setPictureCrop')[0]![2] as { left: number };
  expect(crop.left).toBeCloseTo(0.25, 4);
  await waitFor(async () => expect((await shapes(value)).find((shape) => shape.id === picture.id)!.crop?.left).toBe(25_000));
  expect(value.api.commands.getState('cropPicture', undefined).value).toMatchObject({ left: 0.25 });

  await act(async () => { await value.api.commands.execute('cropPicture', null); });
  await waitFor(() => value.view.getByTestId('pptx-crop'));
  await act(async () => {
    const right = value.view.getByTestId('pptx-crop-e');
    fireEvent.pointerDown(right, { clientX: 0, clientY: 0, pointerId: 9, button: 0 });
    fireEvent.pointerMove(right, { clientX: -10, clientY: 0, pointerId: 9 });
    fireEvent.pointerUp(right, { clientX: -10, clientY: 0, pointerId: 9 });
  });
  await key(value, { key: 'Escape' });
  await waitFor(() => expect(value.view.queryByTestId('pptx-crop')).toBeNull());
  expect(invoked(value, 'setPictureCrop')).toHaveLength(1);
  expect(value.client.state.selection?.kind).toBe('object');

  await act(async () => { await value.api.commands.execute('resetPicture', { size: false }); });
  await waitFor(async () => expect((await shapes(value)).find((shape) => shape.id === picture.id)!.crop?.left).toBe(0));
  await act(async () => { await value.api.commands.execute('altText', { description: 'A photo' }); });
  await waitFor(() => expect(value.api.commands.getState('altText', undefined).value).toMatchObject({ description: 'A photo' }));
  const bytes = Uint8Array.from(Buffer.from(PNG, 'base64')).buffer;
  await act(async () => { await value.api.commands.execute('replaceImage', { contentType: 'image/png', bytes }); });
  await waitFor(() => expect(invoked(value, 'replacePicture')).toHaveLength(1));
});

function cellBoxes(value: Opened): { row: number; column: number; x: number; y: number; w: number; h: number }[] {
  const list = decodeCommandDisplayList(value.client.state.frame!);
  const table = list.primitives.find((primitive): primitive is Extract<SlidePrimitive, { kind: 'table' }> => primitive.kind === 'table')!;
  return table.grid!.cells.map((cell) => {
    const box = table.primitives.slice(cell.primitives[0], cell.primitives[1]).find((primitive) => primitive.kind === 'textBox')!;
    return { row: cell.row, column: cell.column, x: box.x, y: box.y, w: box.w, h: box.h };
  });
}

test('dragging across cells and Shift with the arrows select table cells for the cell commands', async () => {
  const value = await open();
  await act(async () => { expect(await value.api.commands.execute('insertTable', { rows: 3, columns: 3 })).toMatchObject({ ok: true }); });
  await waitFor(() => expect(value.client.state.selection?.kind).toBe('object'));
  const cells = cellBoxes(value);
  const center = (row: number, column: number) => {
    const cell = cells.find((entry) => entry.row === row && entry.column === column)!;
    return { x: cell.x + cell.w / 2, y: cell.y + cell.h / 2 };
  };
  const at = (row: number, column: number) => ({ clientX: center(row, column).x, clientY: center(row, column).y,
    pointerId: 7, isPrimary: true, button: 0, detail: 1 });
  await act(async () => {
    fireEvent.pointerDown(value.canvas, at(0, 0));
    fireEvent.pointerUp(value.stage, at(0, 0));
    await value.api.flushPendingInput();
  });
  await waitFor(() => expect(value.client.state.editState.toolbar.table).toMatchObject({ row: 0, column: 0 }));
  expect(value.api.commands.getState('mergeCells', null).disabledReason?.code).toBe('cell-range-required');

  await act(async () => {
    fireEvent.pointerDown(value.canvas, at(0, 0));
    fireEvent.pointerMove(value.stage, at(0, 1));
    fireEvent.pointerMove(value.stage, at(1, 1));
    fireEvent.pointerUp(value.stage, at(1, 1));
    await value.api.flushPendingInput();
  });
  await waitFor(() => expect(value.client.state.editState.toolbar.table).toMatchObject({ cells: true,
    range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 } }));
  expect(value.commands.filter((command) => command.kind === 'selectTableCells').map((command) => command.payload))
    .toMatchObject([{ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 1 } }, { anchor: { row: 0, column: 0 }, focus: { row: 1, column: 1 } }]);
  expect(value.view.getByTestId('pptx-cell-range').dataset.range).toBe('0,0,1,1');
  expect(value.api.view.getSnapshot().selection).toMatchObject({ kind: 'table', row: 0, column: 0,
    cells: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 } });
  expect(value.api.commands.getState('mergeCells', null).enabled).toBe(true);
  await act(async () => { expect(await value.api.commands.execute('tableCellFill', { color: '#FF0000' })).toMatchObject({ ok: true }); });
  expect(invoked(value, 'setTableCellFill')[0]).toMatchObject([expect.any(String), expect.any(String),
    { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, '#FF0000']);
  await waitFor(() => expect(value.api.commands.getState('tableCellFill', undefined).value).toBe('#FF0000'));
  await act(async () => { expect(await value.api.commands.execute('mergeCells', null)).toMatchObject({ ok: true }); });
  await waitFor(() => expect(value.api.commands.getState('splitCell', null).enabled).toBe(true));

  await act(async () => {
    fireEvent.pointerDown(value.canvas, at(2, 2));
    fireEvent.pointerUp(value.stage, at(2, 2));
    await value.api.flushPendingInput();
  });
  await waitFor(() => expect(value.client.state.editState.toolbar.table).toMatchObject({ row: 2, column: 2 }));
  expect(value.client.state.editState.toolbar.table!.cells).toBeUndefined();
  expect(value.view.queryByTestId('pptx-cell-range')).toBeNull();

  const input = value.view.getByRole('textbox', { name: 'Slide text' });
  const typed = async (init: Record<string, unknown>) => {
    await act(async () => {
      fireEvent.keyDown(input, init);
      await value.api.flushPendingInput();
    });
  };
  await typed({ key: 'ArrowLeft', shiftKey: true });
  await waitFor(() => expect(value.client.state.editState.toolbar.table).toMatchObject({ cells: true,
    range: { firstRow: 2, firstColumn: 1, lastRow: 2, lastColumn: 2 } }));
  await typed({ key: 'ArrowUp', shiftKey: true });
  await waitFor(() => expect(value.client.state.editState.toolbar.table).toMatchObject({ cells: true,
    range: { firstRow: 0, firstColumn: 0, lastRow: 2, lastColumn: 2 } }));
  await act(async () => { expect(await value.api.commands.execute('tableDistribute', { axis: 'columns' })).toMatchObject({ ok: true }); });
  const distributed = invoked(value, 'distributeTable');
  expect(distributed[distributed.length - 1]).toMatchObject([expect.any(String), expect.any(String), 'columns',
    { firstRow: 0, firstColumn: 0, lastRow: 2, lastColumn: 2 }]);
});
