import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import { stampCommentSteps } from '../edits';
import type { CommentSnapshot, PptxReplaceAllReceipt, PptxTextQueryResult } from '../types';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';

const identity = { session: 'review', incarnation: 'review-worker' };
const input = { inputTime: 1, undoGroup: 'review' };
const CREATED = '2026-12-04T10:00:00.000Z';

async function open() {
  const source = await readFile(new URL('../../../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  const state = await rpc.call.openCommandEditor(new Uint8Array(source).buffer, { ...identity });
  return { state,
    command(state: PresentationCommandAck, seq: number, intent: unknown) {
      return rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
        ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
    },
    read: (slideIds: string[]) => rpc.call.readEditor({ ...identity, seq: 0 }, { slideIds }),
    access: <T>(seq: number, method: string, args: unknown[]) =>
      rpc.call.accessCommandEditor({ ...identity, seq }, method as never, args as never) as Promise<T>,
    save: (seq: number) => rpc.call.saveCommandEditor({ ...identity, seq }),
    async dispose() { try { await rpc.dispose(); } finally { registration.dispose(); pair.client.close(); } },
  };
}

function invoke(method: string, ...args: unknown[]): PresentationCommandIntent {
  return { kind: 'invoke', payload: { ...input, method, args } } as unknown as PresentationCommandIntent;
}

test('a_first_thread_on_a_shape_turns_the_deck_modern_and_comments_reach_the_summaries', async () => {
  const session = await open();
  try {
    let ack: PresentationCommandAck = session.state;
    const slideId = ack.slides![0]!.id;
    const read = await session.read([slideId]);
    if (!read.result.ok) throw new Error(read.result.failure.message);
    const shapeId = read.result.slides[0]!.shapes[0]!.id;
    ack = await session.command(ack, 1, invoke('startCommentThread', slideId,
      { author: 'Ana', initials: 'A', text: 'Check the title', created: CREATED, shapeId }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const commentId = (ack as PresentationCommandAck & { mutationResult?: { commentId: string } }).mutationResult!.commentId;
    expect(ack.slides![0]!.comments).toBe(1);
    const stamp = ack.slides![0]!.commentsStamp;
    expect(stamp).toBeString();
    let comments = await session.access<CommentSnapshot[]>(1, 'comments', []);
    expect(comments[0]).toMatchObject({ id: commentId, shapeId, author: 'Ana', resolved: false });
    ack = await session.command(ack, 2, invoke('replyToComment', commentId, { author: 'Ben', text: 'Done', created: CREATED }));
    ack = await session.command(ack, 3, invoke('setCommentText', commentId, 'Check the title again', { name: 'Ana', initials: 'A' }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    ack = await session.command(ack, 4, invoke('setCommentStatus', commentId, true));
    expect(ack.outcomes[0], 'a modern deck resolves').toMatchObject({ status: 'applied', committed: true });
    expect(ack.slides![0]!.commentsStamp).not.toBe(stamp);
    comments = await session.access<CommentSnapshot[]>(4, 'comments', []);
    expect(comments.map((comment) => [comment.text, comment.resolved, comment.parentId === commentId]))
      .toEqual([['Check the title again', true, false], ['Done', false, true]]);
    const saved = await session.save(4);
    const zip = await JSZip.loadAsync(saved.bytes);
    const modern = Object.keys(zip.files).filter((path) => path.startsWith('ppt/comments/modernComment'));
    expect(modern).toHaveLength(1);
    const xml = await zip.file(modern[0]!)!.async('string');
    expect(xml).toContain('Check the title again');
    expect(xml).toContain('status="resolved"');
    for (const seq of [5, 6, 7]) ack = await session.command(ack, seq, { kind: 'undo', payload: input });
    ack = await session.command(ack, 8, { kind: 'undo', payload: input });
    expect(ack.slides![0]!.comments ?? 0, 'the flavor and the thread undo together').toBe(0);
    ack = await session.command(ack, 9, invoke('setCommentFlavor', 'legacy'));
    expect(ack.outcomes[0], 'the deck is legacy again').toMatchObject({ status: 'applied', committed: true });
  } finally { await session.dispose(); }
});

test('comment_invokes_the_engine_would_refuse_are_refused', async () => {
  const session = await open();
  try {
    let ack: PresentationCommandAck = session.state;
    const [first, second] = ack.slides!.map((slide) => slide.id);
    const other = await session.read([second!]);
    if (!other.result.ok) throw new Error(other.result.failure.message);
    ack = await session.command(ack, 1, invoke('addComment', first, { author: 'Ana', text: 'Root', created: CREATED }));
    const root = (ack as PresentationCommandAck & { mutationResult?: { commentId: string } }).mutationResult!.commentId;
    ack = await session.command(ack, 2, invoke('replyToComment', root, { author: 'Ben', text: 'Legacy reply', created: CREATED }));
    expect(ack.outcomes[0], 'legacy decks take replies').toMatchObject({ status: 'applied', committed: true });
    const reply = (ack as PresentationCommandAck & { mutationResult?: { commentId: string } }).mutationResult!.commentId;
    let seq = 3;
    for (const intent of [
      invoke('addComment', first, { author: 'Ana', text: 'x', created: CREATED, shapeId: other.result.slides[0]!.shapes[0]!.id }),
      invoke('addComment', first, { author: 'Ana', text: 'x', created: CREATED, xEmu: 1.5 }),
      invoke('addComment', first, { author: 'Ana', text: '', created: CREATED }),
      invoke('addComment', first, { author: 'Ana', text: 'x', created: CREATED, extra: true }),
      invoke('setCommentText', root, '', { name: 'Ana' }),
      invoke('setCommentText', 'comment:none', 'x', { name: 'Ana' }),
      invoke('setCommentText', root, 'x'),
      invoke('setCommentText', root, 'x', { name: 'Ben' }),
      invoke('setCommentText', root, 'x', { name: 'Ana', initials: 'A' }),
      invoke('setCommentText', reply, 'x', { name: 'Ana' }),
      invoke('replyToComment', reply, { author: 'Ana', text: 'nested', created: CREATED }),
      invoke('setCommentStatus', root, true),
      invoke('replaceAllText', { text: '' }, 'x'),
      invoke('replaceAllText', { text: 'a', other: true }, 'x'),
      invoke('replaceAllText', { text: 'a' }, 'two\nlines'),
      invoke('replaceAllText', { text: 'a'.repeat(4097) }, 'x'),
      invoke('replaceAllText', { text: 'a' }, 'x'.repeat(65537)),
    ]) {
      const refused = await session.command(ack, seq++, intent);
      expect(refused.outcomes[0], JSON.stringify(intent)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
      ack = refused;
    }
    ack = await session.command(ack, seq++, invoke('setCommentText', root, 'Edited by Ana', { name: 'Ana' }));
    expect(ack.outcomes[0], 'the author edits their comment').toMatchObject({ status: 'applied', committed: true });
    ack = await session.command(ack, seq++, invoke('removeComment', reply));
    expect(ack.outcomes[0], 'anyone deletes a comment').toMatchObject({ status: 'applied', committed: true });
  } finally { await session.dispose(); }
});

test('find_reads_every_match_and_replace_all_is_one_undo_step', async () => {
  const session = await open();
  try {
    let ack: PresentationCommandAck = session.state;
    const slideId = ack.slides![1]!.id;
    ack = await session.command(ack, 1, invoke('setSlideNotes', slideId, 'Present the deck. THE END'));
    const found = await session.access<PptxTextQueryResult>(1, 'findAllText', [{ text: 'the' }]);
    expect(found.truncated).toBe(false);
    const notes = found.matches.filter((match) => match.shapeId === undefined);
    expect(notes.map((match) => [match.text, match.start, match.before])).toEqual([['the', 8, 'Present '], ['THE', 18, 'Present the deck. ']]);
    const words = await session.access<PptxTextQueryResult>(1, 'findAllText', [{ text: 'the', wholeWord: true, matchCase: true }]);
    expect(words.matches.every((match) => match.text === 'the')).toBe(true);
    const total = found.matches.filter((match) => match.replaceable).length;
    ack = await session.command(ack, 2, invoke('replaceAllText', { text: 'the' }, 'a'));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const receipt = (ack as PresentationCommandAck & { mutationResult?: { ok: true } & PptxReplaceAllReceipt }).mutationResult!;
    expect(receipt).toMatchObject({ ok: true, replaced: total });
    const after = await session.access<PptxTextQueryResult>(2, 'findAllText', [{ text: 'the' }]);
    expect(after.matches.filter((match) => match.replaceable)).toHaveLength(0);
    ack = await session.command(ack, 3, { kind: 'undo', payload: input });
    const back = await session.access<PptxTextQueryResult>(3, 'findAllText', [{ text: 'the' }]);
    expect(back.matches).toHaveLength(found.matches.length);
  } finally { await session.dispose(); }
});

test('comment_steps_get_a_time_when_they_name_none', () => {
  const request = { expectVersion: 'v', steps: [
    { op: 'addComment', target: { slideId: 's' }, author: 'A', text: 't' },
    { op: 'replyToComment', target: { commentId: 'c' }, author: 'A', text: 't', created: CREATED },
    { op: 'setSlideNotes', target: { slideId: 's' }, text: 'n' },
  ] } as const;
  const stamped = stampCommentSteps(request as never);
  expect(Number.isFinite(Date.parse((stamped.steps[0] as { created: string }).created))).toBe(true);
  expect((stamped.steps[1] as { created: string }).created).toBe(CREATED);
  expect(stamped.steps[2]).toBe(request.steps[2]);
  const plain = { expectVersion: 'v', steps: [request.steps[2]] };
  expect(stampCommentSteps(plain as never)).toBe(plain as never);
});

test('a_first_thread_starts_when_the_only_comments_went_with_their_slide', async () => {
  const session = await open();
  try {
    let ack: PresentationCommandAck = session.state;
    const [first, second] = ack.slides!.map((slide) => slide.id);
    ack = await session.command(ack, 1, invoke('addComment', second, { author: 'Ana', text: 'Gone soon', created: CREATED }));
    ack = await session.command(ack, 2, invoke('deleteSlide', second));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    ack = await session.command(ack, 3, invoke('startCommentThread', first, { author: 'Ana', text: 'Modern', created: CREATED,
      xEmu: 0, yEmu: 0 }));
    expect(ack.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(await session.access<string>(3, 'commentFlavor', [])).toBe('modern');
  } finally { await session.dispose(); }
});
