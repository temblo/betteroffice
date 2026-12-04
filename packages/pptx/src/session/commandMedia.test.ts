import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const identity = { session: "media", incarnation: "media-worker" };
const input = { inputTime: 1, undoGroup: 'media' };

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
    const bytes = await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url));
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    let state: PresentationCommandAck = await rpc.call.openCommandEditor(new Uint8Array(bytes).buffer, {
      ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }], collaboration: true, clientId: 8601,
    });
    let seq = 0;
    return {
      state: () => state,
      handle: () => handle!,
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

const invoke = (method: string, args: unknown[]) => ({ kind: 'invoke', payload: { ...input, method, args } });
const applied = { status: 'applied', committed: true };
const refused = { status: 'refused', reason: 'invalid-payload' };

function mp4(size = 64): Uint8Array {
  const bytes = new Uint8Array(size).fill(7);
  bytes.set([0, 0, 0, 0x18, ...new TextEncoder().encode('ftypmp42')]);
  return bytes;
}

const base64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

function frame(state: PresentationCommandAck) {
  const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = state.frame!;
  return { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
}

test('media inserts with a poster, reports its playback when selected and takes new options', async () => {
  const session = await open();
  try {
    const slide = session.handle().snapshot().slides[0]!;
    const bytes = mp4(1024);
    expect(await session.run(invoke('addMedia', [slide.id, { name: 'Clip', contentType: 'video/mp4',
      mediaBase64: base64(bytes), options: { loop: true } }]))).toMatchObject(applied);
    const shape = session.handle().snapshot().slides[0]!.shapes.find((entry) => entry.name === 'Clip')!;
    expect(shape.media).toMatchObject({ kind: 'video', contentType: 'video/mp4', edited: true,
      options: { play: 'onClick', loop: true, volume: 1 } });
    expect(session.handle().shapeMedia(slide.id, shape.id)).toEqual(shape.media!);
    expect(session.handle().mediaFile(shape.media!.asset!)).toEqual(bytes);
    expect(await session.run({ kind: 'selectObject', payload: { ...input, frame: frame(session.state()), shapeId: shape.id } }))
      .toMatchObject({ status: 'applied' });
    expect(session.state().editState.object).toMatchObject({ media: { kind: 'video', options: { loop: true } } });
    expect(await session.run(invoke('setMediaOptions', [slide.id, shape.id, { play: 'auto', volume: 0.5, trimStartMs: 200 }])))
      .toMatchObject(applied);
    expect(session.state().editState.object).toMatchObject({ media: { options: { play: 'auto', volume: 0.5, trimStartMs: 200 } } });
    const picture = slide.shapes[0]!;
    for (const intent of [
      invoke('addMedia', [slide.id, { contentType: 'video/avi', mediaBase64: base64(bytes) }]),
      invoke('addMedia', [slide.id, { contentType: 'video/mp4', mediaBase64: 'not base64!' }]),
      invoke('addMedia', [slide.id, { contentType: 'video/mp4', mediaBase64: base64(bytes), options: { volume: 2 } }]),
      invoke('addMedia', [slide.id, { contentType: 'video/mp4', mediaBase64: base64(bytes), extra: 1 }]),
      invoke('setMediaOptions', [slide.id, picture.id, { loop: true }]),
      invoke('setMediaOptions', [slide.id, shape.id, { play: 'later' }]),
    ]) expect(await session.run(intent)).toMatchObject(refused);
    expect(await session.run(invoke('addMedia', [slide.id, { contentType: 'audio/mpeg', mediaBase64: base64(bytes) }])))
      .toMatchObject(refused);
  } finally { await session.dispose(); }
});

test('agents add media and set its playback in batches', async () => {
  const session = await open();
  try {
    const handle = session.handle();
    const slide = handle.snapshot().slides[0]!;
    const added = handle.applyEdits({ expectVersion: handle.version(), steps: [
      { op: 'addMedia', target: { slideId: slide.id }, media: { name: 'Agent clip', contentType: 'video/mp4', mediaBase64: base64(mp4()) } },
    ] });
    expect(added).toMatchObject({ ok: true, applied: true });
    const shape = handle.snapshot().slides[0]!.shapes.find((entry) => entry.name === 'Agent clip')!;
    expect(handle.applyEdits({ expectVersion: handle.version(), steps: [
      { op: 'setMediaOptions', target: { slideId: slide.id, shapeId: shape.id }, options: { hideWhenStopped: true } },
    ] })).toMatchObject({ ok: true, applied: true });
    expect(handle.shapeMedia(slide.id, shape.id).options.hideWhenStopped).toBe(true);
    const read = handle.readContent({ slideIds: [slide.id] });
    expect(read.ok && read.slides[0]!.shapes.find((entry) => entry.id === shape.id)?.media?.kind).toBe('video');
  } finally { await session.dispose(); }
});
