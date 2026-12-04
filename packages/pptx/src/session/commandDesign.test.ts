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

const identity = { session: 'design', incarnation: 'design-worker' };
const input = { inputTime: 1, undoGroup: 'design' };
const TITLE = 'ppt/slideLayouts/slideLayout2.xml';
const CONTENT = 'ppt/slideLayouts/slideLayout3.xml';

function fixture(): Promise<Buffer> {
  return readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url));
}

async function open(sourceBytes?: Uint8Array) {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => {
    handle = original(...args);
    return handle;
  });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const state = await rpc.call.openCommandEditor(new Uint8Array(sourceBytes!).buffer,
      { ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] });
    const result = (await rpc.call.readEditor({ ...identity, seq: 0 })).result;
    if (!result.ok) throw new Error(result.failure.message);
    return { state, stories: result.stories, handle: () => handle!,
      command(state: PresentationCommandAck, seq: number, intent: unknown, afterSeq?: number) {
        return rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(afterSeq === undefined ? {} : { afterSeq }), ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
      },
      read: (request?: { slideIds: string[] }) => rpc.call.readEditor({ ...identity, seq: 0 }, request),
      thumbnail: (slideId: string, knownRevision?: number) => rpc.call.thumbnailFrame({ ...identity, slideId, knownRevision }),
      save: (seq: number) => rpc.call.saveCommandEditor({ ...identity, seq }),
      async dispose() { try { await rpc.dispose(); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } },
    };
  } catch (error) {
    opened.mockRestore(); registration.dispose(); pair.client.close();
    throw error;
  }
}

function invoke(method: string, ...args: unknown[]): PresentationCommandIntent {
  return { kind: 'invoke', payload: { ...input, method, args } } as unknown as PresentationCommandIntent;
}

async function threeSlides(session: Awaited<ReturnType<typeof open>>): Promise<PresentationCommandAck> {
  const first = await session.command(session.state, 1, invoke('insertSlide', 1, TITLE, { instantiatePlaceholders: true }));
  return session.command(first, 2, invoke('insertSlide', 2, TITLE, { instantiatePlaceholders: true }));
}

test('design_operations_reach_the_slides_metadata_and_undo', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const ids = ack.slides!.map((slide) => slide.id);
    expect(ids).toHaveLength(3);
    ack = await session.command(ack, 3, invoke('setSlidesHidden', [ids[1]], true));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.slides!.map((slide) => slide.hidden ?? false)).toEqual([false, true, false]);
    ack = await session.command(ack, 4, invoke('addSection', ids[1], 'Middle'));
    expect(ack.sections!.map((section) => [section.name, section.slideIds.length])).toEqual([['Default Section', 1], ['Middle', 2]]);
    expect(ack.slides![2]!.sectionId).toBe(ack.sections![1]!.id);
    ack = await session.command(ack, 5, invoke('moveSection', ack.sections![1]!.id, 0));
    expect(ack.slides!.map((slide) => slide.id)).toEqual([ids[1], ids[2], ids[0]]);
    ack = await session.command(ack, 6, invoke('setSlidesLayout', [ids[1], ids[2]], CONTENT));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.slides!.slice(0, 2).map((slide) => slide.layoutPartPath)).toEqual([CONTENT, CONTENT]);
    ack = await session.command(ack, 7, invoke('setSlidesBackground', ids,
      { kind: 'fill', fill: { type: 'solid', color: { rgb: 'FF0000' } } }));
    expect(ack.slides!.map((slide) => slide.background)).toEqual(ids.map(() => ({ kind: 'color', color: '#FF0000' })));
    ack = await session.command(ack, 8, invoke('setSlideSize',
      { widthEmu: 9_144_000, heightEmu: 6_858_000, sizeType: 'screen4x3' }, 'scale'));
    expect(ack.size).toEqual({ width: 9_144_000, height: 6_858_000 });
    expect(ack.sizeType).toBe('screen4x3');
    const undone = await session.command(ack, 9, { kind: 'undo', payload: input });
    expect(undone.size).toEqual({ width: 12_192_000, height: 6_858_000 });
    const refused = await session.command(undone, 10, invoke('setSlidesHidden', ['slide:none'], true));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    const svg = await session.command(refused, 11, invoke('setSlideBackground', ids[0],
      { kind: 'picture', picture: { contentType: 'image/svg+xml', mediaBase64: 'PHN2Zy8+' } }));
    expect(svg.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  } finally { await session.dispose(); }
});

test('the_master_view_lists_and_edits_masters_and_layouts_then_returns_to_the_slides', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const slides = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 3, { kind: 'activateSlide', payload: { ...input, slideId: slides[1]! } });
    ack = await session.command(ack, 4, { kind: 'setMasterView', payload: { ...input, enabled: true } });
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(ack.masterView).toBe(true);
    expect(ack.slides!.map((slide) => slide.id)).toEqual(ack.masters!.map((master) => master.id));
    const layout = ack.masters!.find((master) => master.partPath === TITLE)!;
    expect(ack.activeSlideId).toBe(layout.id);
    expect(ack.frame?.slideId).toBe(layout.id);
    const shapeId = `${layout.id}:shape:0`;
    ack = await session.command(ack, 5, invoke('setShapeFill', layout.id, shapeId, '#00FF00'));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const read = await session.read({ slideIds: [layout.id] });
    if (!read.result.ok) throw new Error(read.result.failure.message);
    const story = read.result.stories.find((entry) => entry.shapeId === shapeId)!;
    expect(story.slideId).toBe(layout.id);
    const typed = await session.command(ack, 6, { kind: 'insertText', payload: { ...input,
      at: { source: 'confirmed', selection: { slideId: layout.id, shapeId, storyId: story.storyId, anchor: 0, focus: 0,
        affinity: 'downstream' } }, text: 'Layout title' } });
    expect(typed.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    ack = typed;
    const hidden = await session.command(ack, 7, invoke('setSlidesHidden', [layout.id], true));
    expect(hidden.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    ack = await session.command(hidden, 8, { kind: 'setMasterView', payload: { ...input, enabled: false } });
    expect(ack.masterView).toBe(false);
    expect(ack.slides!.map((slide) => slide.id)).toEqual(slides);
    expect(ack.activeSlideId).toBe(slides[1]);
    const saved = await session.save(8);
    const zip = await JSZip.loadAsync(saved.bytes);
    const part = await zip.file(TITLE)!.async('string');
    expect(part).toContain('00FF00');
    expect(part).toContain('Layout title');
  } finally { await session.dispose(); }
});

test('slides_move_to_the_start_of_a_later_section_and_the_first_section_takes_the_given_name', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const ids = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 3, invoke('addSection', ids[1], 'Later', 'Sección predeterminada'));
    expect(ack.sections!.map((section) => section.name)).toEqual(['Sección predeterminada', 'Later']);
    const later = ack.sections![1]!.id;
    ack = await session.command(ack, 4, invoke('moveSlides', [ids[0]], 0, later));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.sections!.map((section) => section.slideIds)).toEqual([[], [ids[0], ids[1], ids[2]]]);
    const outside = await session.command(ack, 5, invoke('moveSlides', [ids[2]], 0, 'section:none'));
    expect(outside.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  } finally { await session.dispose(); }
});

test('undo_in_the_master_view_reaches_only_master_edits_and_layout_edits_repaint_their_slides', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const slides = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 3, invoke('setSlidesHidden', [slides[0]], true));
    expect(ack.editState.canUndo).toBe(true);
    ack = await session.command(ack, 4, { kind: 'setMasterView', payload: { ...input, enabled: true } });
    expect(ack.editState.canUndo, 'the slide edit is out of view').toBe(false);
    const layout = ack.masters!.find((master) => master.partPath === TITLE)!;
    ack = await session.command(ack, 5, invoke('setSlidesBackground', [layout.id],
      { kind: 'fill', fill: { type: 'solid', color: { rgb: '123456' } } }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.editState.canUndo).toBe(true);
    ack = await session.command(ack, 6, { kind: 'undo', payload: input });
    expect(ack.editState.canUndo).toBe(false);
    ack = await session.command(ack, 7, { kind: 'redo', payload: input });
    ack = await session.command(ack, 8, { kind: 'setMasterView', payload: { ...input, enabled: false } });
    expect(ack.editState.canUndo).toBe(true);
    const onTitle = ack.slides!.filter((slide) => slide.layoutPartPath === TITLE).map((slide) => slide.id);
    expect(onTitle.length).toBeGreaterThan(0);
    ack = await session.command(ack, 9, { kind: 'undo', payload: input });
    for (const id of onTitle) expect(ack.dirtySlideIds).toContain(id);
    ack = await session.command(ack, 10, { kind: 'redo', payload: input });
    const shapeId = `${layout.id}:shape:0`;
    ack = await session.command(ack, 11, { kind: 'applyEdits', payload: { ...input, request: {
      expectVersion: ack.version, source: 'agent', steps: [{ op: 'setShapeRect', target: { slideId: layout.id, shapeId },
        rect: { x: 100_000, y: 100_000, width: 4_000_000, height: 1_000_000 } }] } } } as never);
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    for (const id of onTitle) expect(ack.dirtySlideIds).toContain(id);
    const saved = await session.save(11);
    const zip = await JSZip.loadAsync(saved.bytes);
    expect(await zip.file(TITLE)!.async('string')).toContain('123456');
  } finally { await session.dispose(); }
});

test('hiding_the_last_shown_slides_is_refused', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const ids = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 3, invoke('setSlidesHidden', [ids[0], ids[1]], true));
    const refused = await session.command(ack, 4, invoke('setSlidesHidden', [ids[2]], true));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  } finally { await session.dispose(); }
});
