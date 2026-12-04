import { describe, expect, test } from 'bun:test';
import type { CommentSnapshot } from '@betteroffice/pptx';
import { evaluatePptxCommand } from './evaluate';
import { commentThread, type PptxReviewEnvironment } from './reviewGates';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';
import { commentThreads } from '../worker/peerlessComments';
import { commentPinPoint } from '../worker/PeerlessCommentPins';

const CREATED = '2026-12-04T10:00:00.000Z';

function comment(id: string, overrides: Partial<CommentSnapshot> = {}): CommentSnapshot {
  return { id, slideId: 'a', author: 'Ana', initials: 'A', text: id, created: CREATED, xEmu: 9525, yEmu: 19050,
    parentId: null, resolved: false, ...overrides };
}

const comments = [
  comment('c1', { shapeId: 'title' }),
  comment('r1', { parentId: 'c1', author: 'Ben', initials: 'B' }),
  comment('c2', { slideId: 'b', resolved: true, author: 'Ben' }),
  comment('c0', { slideId: 'b' }),
  comment('gone', { slideId: 'deleted' }),
];

function review(overrides: Partial<PptxReviewEnvironment> = {}): PptxReviewEnvironment {
  return { threads: commentThreads(comments, ['a', 'b']), flavor: 'modern', selectedCommentId: null,
    author: { name: 'Ana', initials: 'A' }, slideId: 'a', shapeIds: ['body'], masterView: false, ...overrides };
}

function state<K extends PptxCommandId>(id: K, args?: PptxCommandArgs[K], overrides: Partial<PptxReviewEnvironment> = {},
  readOnly = false) {
  return evaluatePptxCommand(id, args, testEnvironment({ review: review(overrides), readOnly }));
}

describe('comment threads', () => {
  test('group replies under their thread in slide order and leave out deleted slides', () => {
    const threads = commentThreads(comments, ['a', 'b']);
    expect(threads.map((thread) => [thread.id, thread.slideId, thread.replies.map((reply) => reply.id)]))
      .toEqual([['c1', 'a', ['r1']], ['c2', 'b', []], ['c0', 'b', []]]);
    expect(threads[0]!.anchor).toEqual({ kind: 'shape', shapeId: 'title', xEmu: 9525, yEmu: 19050 });
    expect(threads[1]!.anchor).toEqual({ kind: 'point', xEmu: 9525, yEmu: 19050 });
    expect(Object.isFrozen(threads[0])).toBe(true);
    expect(commentThread(review({ selectedCommentId: 'r1' }), undefined)?.id).toBe('c1');
  });

  test('pins follow a shape and fall back to the comment point', () => {
    const [onShape, onPoint] = commentThreads(comments, ['a', 'b']);
    const bounds = (shapeId: string) => shapeId === 'title' ? { x: 10, y: 20, width: 100, height: 40 } : null;
    expect(commentPinPoint(onShape!, 1 / 9525, bounds)).toEqual({ x: 110, y: 20 });
    expect(commentPinPoint(onShape!, 1 / 9525, () => null)).toEqual({ x: 1, y: 2 });
    expect(commentPinPoint(onPoint!, 1 / 9525, bounds)).toEqual({ x: 1, y: 2 });
  });
});

describe('comment and find commands', () => {
  test('have labels and are document edits a read-only editor refuses', () => {
    for (const [id, args] of [['addComment', { text: 'x' }], ['replyComment', { text: 'x', commentId: 'c1' }],
      ['editComment', { commentId: 'c1', text: 'x' }], ['resolveComment', { resolved: true, commentId: 'c1' }],
      ['deleteComment', { commentId: 'r1' }], ['replaceAll', { query: { text: 'a' }, replacement: 'b' }],
      ['replaceText', { match: { slideIndex: 0, slideId: 'a', start: 0, end: 1, text: 'a', before: '', after: '',
        replaceable: true }, replacement: 'b' }]] as const) {
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument, id).toBe(true);
      expect(state(id, args as never).enabled, id).toBe(true);
      expect(state(id, args as never, {}, true).disabledReason?.code, id).toBe('read-only');
      expect(state(id, args as never, { masterView: true }).disabledReason?.code, id).toBe('master-view');
    }
  });

  test('adding needs an author and a shape or point', () => {
    expect(state('addComment', { text: 'x' }, { author: null }).disabledReason?.code).toBe('comment-author-required');
    expect(state('addComment', { text: 'x', author: { name: 'Agent' } }, { author: null }).enabled).toBe(true);
    expect(state('addComment', { text: 'x' }, { shapeIds: [] }).disabledReason?.code).toBe('shape-required');
    expect(state('addComment', { text: 'x', point: { xEmu: 1, yEmu: 2 } }, { shapeIds: [] }).enabled).toBe(true);
    expect(state('addComment', { text: 'x', point: { xEmu: 1.5, yEmu: 2 } }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('addComment', { text: '' }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('addComment', { text: 'x', shapeId: 's', point: { xEmu: 1, yEmu: 2 } }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('addComment', { text: 'x', author: { name: ' ' } }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('addComment', { text: 'x' }, { slideId: null }).disabledReason?.code).toBe('slide-required');
  });

  test('replies, edits, resolves and deletes act on the named or selected comment', () => {
    expect(state('replyComment', { text: 'x' }).disabledReason?.code).toBe('comment-required');
    expect(state('replyComment', { text: 'x' }, { selectedCommentId: 'r1' }).enabled).toBe(true);
    expect(state('replyComment', { text: 'x', commentId: 'missing' }).disabledReason?.code).toBe('comment-required');
    expect(state('editComment', { commentId: 'c1', text: 'x' }).enabled).toBe(true);
    expect(state('editComment', { commentId: 'r1', text: 'x' }).disabledReason?.code, 'Ben wrote it').toBe('not-comment-author');
    expect(state('editComment', { commentId: 'c1', text: 'x' }, { author: null }).disabledReason?.code)
      .toBe('comment-author-required');
    expect(state('resolveComment', { resolved: true }, { selectedCommentId: 'c2' })).toMatchObject({ enabled: true,
      value: true, active: true });
    expect(state('resolveComment', { resolved: true, commentId: 'c1' })).toMatchObject({ value: false, active: false });
    expect(state('resolveComment', { resolved: true, commentId: 'c1' }, { flavor: 'legacy' }).disabledReason?.code)
      .toBe('legacy-comments');
    expect(state('deleteComment', null).disabledReason?.code).toBe('comment-required');
    expect(state('deleteComment', null, { selectedCommentId: 'r1' }).enabled).toBe(true);
  });

  test('find and replace arguments are checked', () => {
    expect(state('replaceAll', { query: { text: '' }, replacement: 'b' }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('replaceAll', { query: { text: 'a', matchCase: 'yes' } as never, replacement: 'b' }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('replaceAll', { query: { text: 'a' }, replacement: 'two\nlines' }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('replaceAll', { query: { text: 'a', wholeWord: true, includeNotes: false }, replacement: '' }).enabled)
      .toBe(true);
    expect(state('replaceText', { match: { slideIndex: 0, slideId: 'a', start: 3, end: 3, text: '', before: '', after: '',
      replaceable: true }, replacement: 'b' }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('find and replace sizes match what the worker takes', () => {
    expect(state('replaceAll', { query: { text: 'a'.repeat(4096) }, replacement: 'b' }).enabled).toBe(true);
    expect(state('replaceAll', { query: { text: 'a'.repeat(4097) }, replacement: 'b' }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(state('replaceAll', { query: { text: 'a' }, replacement: 'b'.repeat(65536) }).enabled).toBe(true);
    expect(state('replaceAll', { query: { text: 'a' }, replacement: 'b'.repeat(65537) }).disabledReason?.code)
      .toBe('invalid-arguments');
    const match = { slideIndex: 0, slideId: 'a', start: 0, end: 1, text: 'a', before: '', after: '', replaceable: true };
    expect(state('replaceText', { match, replacement: 'b'.repeat(65537) }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('replaceText', { match: { ...match, replaceable: false }, replacement: 'b' }).disabledReason?.code)
      .toBe('match-not-replaceable');
  });

  test('only the author by name and initials edits a comment, and anyone deletes one', () => {
    expect(state('editComment', { commentId: 'c1', text: 'x' }, { author: { name: 'Ana', initials: 'AN' } })
      .disabledReason?.code).toBe('not-comment-author');
    expect(state('editComment', { commentId: 'c1', text: 'x' }, { author: { name: 'Ana' } })
      .disabledReason?.code).toBe('not-comment-author');
    expect(state('deleteComment', { commentId: 'r1' }, { author: { name: 'Cy' } }).enabled).toBe(true);
    expect(state('deleteComment', { commentId: 'r1' }, { author: null }).enabled).toBe(true);
  });
});
