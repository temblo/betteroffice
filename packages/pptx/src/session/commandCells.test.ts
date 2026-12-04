import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const identity = { session: 'cells', incarnation: 'cells-worker' };
const input = { inputTime: 1, undoGroup: 'cells' };
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAEElEQVR4nGP4z8DAwMDAAAAYAAH/ddtxlQAAAABJRU5ErkJggg==';

async function deck(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/table-basic.pptx', import.meta.url)));
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(/ (gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, ''));
  return zip.generateAsync({ type: 'uint8array' });
}

async function open() {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle | undefined;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => (handle = original(...args)));
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  const dispose = async () => { try { await rpc.dispose(); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } };
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    let state: PresentationCommandAck = await rpc.call.openCommandEditor(new Uint8Array(await deck()).buffer, {
      ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }], collaboration: true, clientId: 8301,
    });
    let seq = 0;
    const table = () => {
      const slide = handle!.snapshot().slides[0]!;
      const shape = slide.shapes.find((shape) => (shape.graphic as { type?: string } | null)?.type === 'table')!;
      return { slide: slide.id, shape: shape.id, snapshot: shape,
        graphic: shape.graphic as { grid: number[]; rows: { height: number; cells: { gridSpan?: number; merged?: boolean; fill?: unknown }[] }[];
          properties: Record<string, boolean> } };
    };
    return {
      state: () => state,
      handle: () => handle!,
      table,
      cell(row: number, column: number) {
        const { slide, shape, graphic, snapshot } = table();
        return { slideId: slide, shapeId: shape, storyId: snapshot.textStories[row * graphic.grid.length + column]!.id,
          anchor: 0, focus: 0, affinity: 'downstream' as const };
      },
      async run(intent: unknown) {
        seq += 1;
        state = await rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
        return state.outcomes[0];
      },
      dispose,
    };
  } catch (error) {
    await dispose();
    throw error;
  }
}

function frame(state: PresentationCommandAck) {
  const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = state.frame!;
  return { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
}

const invoke = (method: string, args: unknown[]) => ({ kind: 'invoke', payload: { ...input, method, args } });
const applied = { status: 'applied', committed: true };
const refused = { status: 'refused', reason: 'invalid-payload' };

test('selected cells take fills, borders, merges, splits and distribution, and report their state', async () => {
  const session = await open();
  try {
    const { slide, shape } = session.table();
    expect(await session.run({ kind: 'setSelection', payload: { ...input, selection: session.cell(0, 0) } })).toMatchObject({ status: 'applied' });
    expect(await session.run({ kind: 'selectTableCells', payload: { ...input, slideId: slide, shapeId: shape,
      anchor: { row: 0, column: 0 }, focus: { row: 1, column: 1 } } })).toMatchObject({ status: 'applied' });
    expect(session.state().editState.toolbar.table).toMatchObject({ shapeId: shape, row: 0, column: 0, cells: true,
      range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, merged: false });
    const range = session.state().editState.toolbar.table!.range!;
    expect(await session.run(invoke('setTableCellFill', [slide, shape, range, '#12ab34']))).toMatchObject(applied);
    expect(session.state().editState.toolbar.table).toMatchObject({ cells: true, fill: '#12AB34' });
    expect(await session.run(invoke('setTableCellBorders', [slide, shape, range, { edges: 'outside', color: '#000000', widthPt: 2 }])))
      .toMatchObject(applied);
    expect(await session.run(invoke('mergeTableCells', [slide, shape, range]))).toMatchObject(applied);
    expect(session.table().graphic.rows[0]!.cells[0]!.gridSpan).toBe(2);
    expect(session.state().editState.toolbar.table).toMatchObject({ merged: true });
    expect(await session.run(invoke('splitTableCell', [slide, shape, 1, 1]))).toMatchObject(applied);
    expect(session.state().editState.toolbar.table).toMatchObject({ merged: false });
    expect(await session.run(invoke('distributeTable', [slide, shape, 'columns']))).toMatchObject(applied);
    const grid = session.table().graphic.grid;
    expect(new Set(grid.slice(0, -1)).size).toBe(1);
    expect(await session.run(invoke('setTableStyleOptions', [slide, shape, { bandRow: false, firstCol: true }]))).toMatchObject(applied);
    expect(session.state().editState.toolbar.table!.style).toMatchObject({ bandRow: false, firstCol: true });

    for (const intent of [
      invoke('setTableCellFill', [slide, shape, { firstRow: 0, firstColumn: 0, lastRow: 9, lastColumn: 0 }, '#FFFFFF']),
      invoke('setTableCellFill', [slide, shape, range, 'red']),
      invoke('setTableCellBorders', [slide, shape, range, { edges: 'diagonal' }]),
      invoke('mergeTableCells', [slide, shape, { firstRow: 2, firstColumn: 2, lastRow: 2, lastColumn: 2 }]),
      invoke('splitTableCell', [slide, shape, 2, 2]),
      invoke('distributeTable', [slide, shape, 'rows', { firstRow: 1, firstColumn: 0, lastRow: 1, lastColumn: 2 }]),
      invoke('setTableStyleOptions', [slide, shape, {}]),
    ]) expect(await session.run(intent)).toMatchObject(refused);

    expect(await session.run({ kind: 'setSelection', payload: { ...input, selection: session.cell(2, 2) } })).toMatchObject({ status: 'applied' });
    expect(session.state().editState.toolbar.table).toMatchObject({ row: 2, column: 2,
      range: { firstRow: 2, firstColumn: 2, lastRow: 2, lastColumn: 2 } });
    expect(session.state().editState.toolbar.table!.cells).toBeUndefined();
    expect(await session.run({ kind: 'selectTableCells', payload: { ...input, slideId: slide, shapeId: shape,
      anchor: { row: 0, column: 0 }, focus: { row: 9, column: 0 } } })).toMatchObject(refused);
  } finally { await session.dispose(); }
});

test('an added table is selected, and a picture crops, takes a new image, resets and keeps alt text', async () => {
  const session = await open();
  try {
    const { slide } = session.table();
    expect(await session.run(invoke('addTable', [slide, { rows: 2, columns: 3, cells: [['a', 'b']] }]))).toMatchObject(applied);
    const added = session.state().selection;
    expect(added).toMatchObject({ kind: 'object' });
    expect(session.handle().snapshot().slides[0]!.shapes.some((shape) => shape.id === (added as { shapeId: string }).shapeId)).toBe(true);
    expect(await session.run(invoke('addTable', [slide, { rows: 0, columns: 3 }]))).toMatchObject(refused);

    const bytes = Uint8Array.from(atob(PNG), (char) => char.charCodeAt(0));
    expect(await session.run({ kind: 'insertPicture', payload: { ...input, slideId: slide, name: 'Photo',
      rect: { x: 0, y: 0, width: 2_000_000, height: 1_000_000 }, contentType: 'image/png', bytes: bytes.buffer } })).toMatchObject(applied);
    const picture = session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.name === 'Photo')!;
    expect(await session.run({ kind: 'selectObject', payload: { ...input, frame: frame(session.state()), shapeId: picture.id } }))
      .toMatchObject({ status: 'applied' });
    expect(session.state().editState.object).toMatchObject({ picture: { crop: { left: 0, top: 0, right: 0, bottom: 0 } },
      altText: { title: '', description: '', decorative: false } });
    expect(await session.run(invoke('setPictureCrop', [slide, picture.id, { left: 0.5, top: 0, right: 0, bottom: 0 }]))).toMatchObject(applied);
    expect(session.state().editState.object).toMatchObject({ picture: { crop: { left: 0.5, top: 0, right: 0, bottom: 0 } } });
    const cropped = session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.id === picture.id)!;
    expect(cropped.width).toBe(1_000_000);
    expect(cropped.crop).toEqual({ left: 50_000, top: 0, right: 0, bottom: 0 });
    expect(await session.run(invoke('setShapeAltText', [slide, picture.id, { title: 'Photo', description: 'Two pixels' }])))
      .toMatchObject(applied);
    expect(session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.id === picture.id)!.description).toBe('Two pixels');
    expect(session.state().editState.object).toMatchObject({ altText: { title: 'Photo', description: 'Two pixels' } });
    expect(await session.run(invoke('replacePicture', [slide, picture.id, { contentType: 'image/png', mediaBase64: PNG }])))
      .toMatchObject(applied);
    expect(await session.run(invoke('resetPicture', [slide, picture.id]))).toMatchObject(applied);
    const reset = session.handle().snapshot().slides[0]!.shapes.find((shape) => shape.id === picture.id)!;
    expect(reset.crop).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
    for (const intent of [
      invoke('setPictureCrop', [slide, picture.id, { left: 0.6, top: 0, right: 0.6, bottom: 0 }]),
      invoke('setPictureCrop', [slide, session.table().shape, { left: 0.1, top: 0, right: 0, bottom: 0 }]),
      invoke('replacePicture', [slide, picture.id, { contentType: 'text/plain', mediaBase64: PNG }]),
      invoke('replacePicture', [slide, picture.id, { contentType: 'image/png', mediaBase64: 'not base64!' }]),
      invoke('setShapeAltText', [slide, picture.id, { title: 7 }]),
    ]) expect(await session.run(intent)).toMatchObject(refused);
  } finally { await session.dispose(); }
});
