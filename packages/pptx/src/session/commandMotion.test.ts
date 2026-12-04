import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import type { SlideMotion } from '../types';
import { registerPresentationCommandHandlers } from './commandHost';
import { validAnimationPatch, validTransitionPatch } from '../motion';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const identity = { session: 'motion', incarnation: 'motion-worker' };
const input = { inputTime: 1, undoGroup: 'motion' };
const TITLE = 'ppt/slideLayouts/slideLayout2.xml';

function fixture(): Promise<Buffer> {
  return readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url));
}

async function open(sourceBytes: Uint8Array) {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const state = await rpc.call.openCommandEditor(new Uint8Array(sourceBytes).buffer,
      { ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] });
    return { state,
      command(state: PresentationCommandAck, seq: number, intent: unknown) {
        return rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
      },
      read: (slideIds: string[]) => rpc.call.readEditor({ ...identity, seq: 0 }, { slideIds }),
      motion: (seq: number, slideId: string) =>
        rpc.call.accessCommandEditor({ ...identity, seq }, 'slideMotion', [slideId]) as Promise<SlideMotion>,
      save: (seq: number) => rpc.call.saveCommandEditor({ ...identity, seq }),
      async dispose() { try { await rpc.dispose(); } finally { registration.dispose(); pair.client.close(); } },
    };
  } catch (error) {
    registration.dispose(); pair.client.close();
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

test('transitions_and_effects_reach_the_slides_metadata_the_motion_read_undo_and_save', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const ids = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 3, invoke('setSlidesTransition', ids, { kind: 'push', direction: 'up', durationMs: 1200 }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(ack.slides!.map((slide) => slide.transition?.kind)).toEqual(['push', 'push', 'push']);
    const before = await session.motion(3, ids[1]!);
    expect(before.transition).toEqual({ kind: 'push', direction: 'up', durationMs: 1200, advanceOnClick: true });
    expect(before.animations ?? []).toEqual([]);
    const read = await session.read([ids[1]!]);
    if (!read.result.ok) throw new Error(read.result.failure.message);
    const shapeId = read.result.slides[0]!.shapes[0]!.id;
    ack = await session.command(ack, 4, invoke('addAnimation', ids[1], { shapeId, class: 'entrance', effect: 'fly',
      direction: 'left' }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const added = (ack as PresentationCommandAck & { mutationResult?: { animationId: string } }).mutationResult!;
    ack = await session.command(ack, 5, invoke('addAnimation', ids[1], { shapeId, class: 'emphasis', effect: 'spin',
      amount: 90, trigger: 'afterPrevious' }));
    ack = await session.command(ack, 6, invoke('setAnimation', ids[1], added.animationId, { effect: 'wipe', durationMs: 900 }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    let motion = await session.motion(6, ids[1]!);
    expect(motion.animations!.map((effect) => [effect.effect, effect.direction, effect.durationMs]))
      .toEqual([['wipe', 'left', 900], ['spin', 'clockwise', 2000]]);
    const spin = motion.animations![1]!.id;
    ack = await session.command(ack, 7, invoke('moveAnimation', ids[1], spin, 0));
    motion = await session.motion(7, ids[1]!);
    expect(motion.animations!.map((effect) => effect.effect)).toEqual(['spin', 'wipe']);
    expect(ack.slides![1]!.animations).toBe(2);
    ack = await session.command(ack, 8, invoke('removeAnimation', ids[1], spin));
    expect(ack.slides![1]!.animations).toBe(1);
    const saved = await session.save(8);
    const zip = await JSZip.loadAsync(saved.bytes);
    const slides = await Promise.all(Object.keys(zip.files).filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path))
      .map(async (path) => zip.file(path)!.async('string')));
    expect(slides.filter((xml) => xml.includes('<p:push dir="u"/>'))).toHaveLength(3);
    expect(slides.filter((xml) => xml.includes('presetClass="entr"') && xml.includes('wipe(right)'))).toHaveLength(1);
    for (const seq of [9, 10, 11, 12, 13]) {
      ack = await session.command(ack, seq, { kind: 'undo', payload: input });
    }
    expect(ack.slides!.map((slide) => slide.animations ?? 0)).toEqual([0, 0, 0]);
    ack = await session.command(ack, 14, { kind: 'undo', payload: input });
    expect(ack.slides!.map((slide) => slide.transition ?? null), 'one undo step for every slide').toEqual([null, null, null]);
    expect(ack.slides!.every((slide) => !('transition' in slide))).toBe(true);
  } finally { await session.dispose(); }
});

test('transition_and_effect_invokes_the_engine_would_refuse_are_refused', async () => {
  const session = await open(await fixture());
  try {
    let ack = await threeSlides(session);
    const ids = ack.slides!.map((slide) => slide.id);
    const read = await session.read([ids[1]!]);
    if (!read.result.ok) throw new Error(read.result.failure.message);
    const shapeId = read.result.slides[0]!.shapes[0]!.id;
    for (const [seq, intent] of [
      [3, invoke('setSlideTransition', ids[0], { kind: 'vortex' })],
      [4, invoke('setSlideTransition', ids[0], { kind: 'fade', direction: 'up' })],
      [5, invoke('setSlideTransition', ids[0], { kind: 'push', throughBlack: true })],
      [6, invoke('setSlideTransition', 'slide:none', { kind: 'fade' })],
      [7, invoke('setSlidesTransition', [ids[0], ids[0]], { kind: 'fade' })],
      [8, invoke('addAnimation', ids[1], { shapeId, class: 'entrance', effect: 'fade', byParagraph: true })],
      [9, invoke('addAnimation', ids[1], { shapeId, class: 'emphasis', effect: 'fly' })],
      [10, invoke('addAnimation', ids[1], { shapeId, class: 'entrance', effect: 'fly', direction: 'up' })],
      [11, invoke('addAnimation', ids[1], { shapeId: 'shape:none', class: 'entrance', effect: 'fade' })],
      [12, invoke('setAnimation', ids[1], 'animation:none', { delayMs: 10 })],
      [13, invoke('moveAnimation', ids[1], 'animation:none', 0)],
    ] as const) {
      const refused = await session.command(ack, seq, intent);
      expect(refused.outcomes[0], JSON.stringify(intent)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      ack = refused;
    }
  } finally { await session.dispose(); }
});

test('patch_checks_follow_the_engine_rules', () => {
  expect(validTransitionPatch({ kind: 'wipe', direction: 'down' }, 'none')).toBe(true);
  expect(validTransitionPatch({ direction: 'down' }, 'fade')).toBe(false);
  expect(validTransitionPatch({ advanceAfterMs: null }, 'fade')).toBe(true);
  expect(validTransitionPatch({ durationMs: 0 }, 'fade')).toBe(false);
  expect(validTransitionPatch({}, 'fade')).toBe(false);
  const shapes = [{ id: 's', kind: 'shape', textStories: [{ id: 't', length: 3,
    paragraphs: [{ runs: [{ text: 'abc' }] }] }], children: [] }] as never;
  const unmodeled = { id: 'a', shapeId: 's', class: 'path', trigger: 'onClick', delayMs: 0, durationMs: 1000 } as const;
  expect(validAnimationPatch({ delayMs: 200 }, unmodeled, shapes)).toBe(true);
  expect(validAnimationPatch({ durationMs: 200 }, unmodeled, shapes)).toBe(false);
  expect(validAnimationPatch({ class: 'entrance' }, unmodeled, shapes)).toBe(true);
  const fly = { id: 'b', shapeId: 's', class: 'entrance', effect: 'fly', direction: 'left', trigger: 'onClick', delayMs: 0,
    durationMs: 500 } as const;
  expect(validAnimationPatch({ effect: 'float' }, fly, shapes)).toBe(true);
  expect(validAnimationPatch({ byParagraph: true }, fly, shapes)).toBe(true);
  expect(validAnimationPatch({ class: 'emphasis', effect: 'spin', amount: 5000 }, fly, shapes)).toBe(false);
});
