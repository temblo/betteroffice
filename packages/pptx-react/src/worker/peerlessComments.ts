import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { CommentFlavor, CommentSnapshot } from '@betteroffice/pptx';
import { invokePeerless } from './peerlessObjectCommands';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import type { PptxCommandArgs } from '../commands/types';
import type { PptxCommentAuthor, PptxReviewEnvironment } from '../commands/reviewGates';
import { commentThread } from '../commands/reviewGates';

/** @experimental One comment or reply. */
export interface PptxViewComment {
  id: string;
  author: string;
  initials: string;
  text: string;
  /** ISO 8601, as the file or the editor wrote it; `null` when the file has none. */
  created: string | null;
}

/** @experimental Where a thread's pin sits: a point of the slide, or a shape, in EMU. */
export type PptxViewCommentAnchor =
  | { kind: 'point'; xEmu: number; yEmu: number }
  /** The pin follows the shape; the point is where the file keeps it. */
  | { kind: 'shape'; shapeId: string; xEmu: number; yEmu: number };

/** @experimental A comment and its replies. */
export interface PptxViewCommentThread extends PptxViewComment {
  slideId: string;
  resolved: boolean;
  anchor: PptxViewCommentAnchor;
  /** Oldest first. */
  replies: readonly PptxViewComment[];
}

interface CommentState {
  stamp: string;
  threads: readonly PptxViewCommentThread[];
  flavor: CommentFlavor;
  pending: { stamp: string; promise: Promise<readonly PptxViewCommentThread[]> } | null;
  listeners: Set<() => void>;
  selected: string | null;
}

const states = new WeakMap<PeerlessPresentation, CommentState>();
const NONE: readonly PptxViewCommentThread[] = Object.freeze([]);

function state(run: PeerlessPresentation): CommentState {
  let current = states.get(run);
  if (!current) {
    current = { stamp: '', threads: NONE, flavor: 'legacy', pending: null, listeners: new Set(), selected: null };
    states.set(run, current);
  }
  return current;
}

function notify(current: CommentState): void {
  for (const listener of [...current.listeners]) listener();
}

/** What the comment read depends on: each slide's comments, and the slides' order. */
function stampOf(run: PeerlessPresentation): string {
  return run.client.state.slides.map((slide) => slide.commentsStamp ? `${slide.id}:${slide.commentsStamp}` : '')
    .filter(Boolean).join('|');
}

/** @internal Comments as threads, in deck slide order and then as they were made. */
export function commentThreads(comments: readonly CommentSnapshot[],
  slideIds: readonly string[]): PptxViewCommentThread[] {
  const order = new Map(slideIds.map((id, index) => [id, index]));
  const view = (comment: CommentSnapshot): PptxViewComment => Object.freeze({ id: comment.id, author: comment.author,
    initials: comment.initials, text: comment.text, created: comment.created });
  return comments.filter((comment) => !comment.parentId && order.has(comment.slideId))
    .map((root, index) => ({ root, index }))
    .sort((a, b) => order.get(a.root.slideId)! - order.get(b.root.slideId)! || a.index - b.index)
    .map(({ root }) => Object.freeze({
      ...view(root),
      slideId: root.slideId,
      resolved: root.resolved,
      anchor: Object.freeze(root.shapeId
        ? { kind: 'shape' as const, shapeId: root.shapeId, xEmu: root.xEmu, yEmu: root.yEmu }
        : { kind: 'point' as const, xEmu: root.xEmu, yEmu: root.yEmu }),
      replies: Object.freeze(comments.filter((reply) => reply.parentId === root.id).map(view)),
    }));
}

/** @internal Reads the deck's comment threads, from the cache while no slide's comments changed. */
export function loadPeerlessComments(run: PeerlessPresentation): Promise<readonly PptxViewCommentThread[]> {
  run.require();
  const current = state(run);
  const stamp = stampOf(run);
  if (stamp === current.stamp) return Promise.resolve(current.threads);
  if (!stamp) {
    current.stamp = stamp;
    current.threads = NONE;
    queueMicrotask(() => notify(current));
    return Promise.resolve(NONE);
  }
  if (current.pending?.stamp === stamp) return current.pending.promise;
  const access = run.client.access;
  if (!access) return Promise.resolve(current.threads);
  const promise = Promise.all([access('comments'), access('commentFlavor')]).then(([comments, flavor]) => {
    if (current.pending?.promise === promise) current.pending = null;
    current.stamp = stamp;
    current.flavor = flavor;
    current.threads = Object.freeze(commentThreads(comments, run.client.state.slides.map((slide) => slide.id)));
    notify(current);
    return current.threads;
  }, (error: unknown) => {
    if (current.pending?.promise === promise) current.pending = null;
    throw error;
  });
  current.pending = { stamp, promise };
  return promise;
}

/** @internal The last threads read, refreshed in the background once a slide's comments change. */
export function peerlessComments(run: PeerlessPresentation): readonly PptxViewCommentThread[] {
  const current = state(run);
  if (current.stamp !== stampOf(run)) void loadPeerlessComments(run).catch(() => undefined);
  return current.threads;
}

/** @internal Whether the deck keeps modern threads, which can be resolved, as last read. */
export function peerlessCommentFlavor(run: PeerlessPresentation): CommentFlavor {
  return state(run).flavor;
}

/** @internal Calls `listener` when a read lands or the selected thread changes. */
export function subscribePeerlessComments(run: PeerlessPresentation, listener: () => void): () => void {
  const current = state(run);
  current.listeners.add(listener);
  return () => { current.listeners.delete(listener); };
}

/** @internal The thread the host or a pin selected. */
export function peerlessCommentSelection(run: PeerlessPresentation): string | null {
  return state(run).selected;
}

/** @internal */
export function setPeerlessCommentSelection(run: PeerlessPresentation, commentId: string | null): void {
  const current = state(run);
  if (current.selected === commentId) return;
  current.selected = commentId;
  notify(current);
}

/** @internal The review environment of a running editor. */
export function peerlessReviewEnvironment(run: PeerlessPresentation, author: PptxCommentAuthor | null,
  shapeIds: readonly string[]): PptxReviewEnvironment {
  const threads = peerlessComments(run);
  const selected = peerlessCommentSelection(run);
  return {
    threads,
    flavor: peerlessCommentFlavor(run),
    selectedCommentId: threads.some((thread) => thread.id === selected ||
      thread.replies.some((reply) => reply.id === selected)) ? selected : null,
    author,
    slideId: run.store.getSnapshot().confirmed?.frame.slideId ?? null,
    shapeIds,
    masterView: run.client.state.masterView ?? false,
  };
}

function refused(ack: PresentationCommandAck): boolean {
  return ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled');
}

type ReviewCommand = 'addComment' | 'replyComment' | 'editComment' | 'resolveComment' | 'deleteComment';

/** @internal Runs a comment command on what it names or the selection; `null` when there is nothing to act on. */
export function peerlessCommentCommand<K extends ReviewCommand>(run: PeerlessPresentation, review: PptxReviewEnvironment,
  id: K, args: PptxCommandArgs[K]): Promise<PresentationCommandAck> | null {
  const created = new Date().toISOString();
  switch (id) {
    case 'addComment': {
      const value = args as PptxCommandArgs['addComment'];
      const author = value.author ?? review.author;
      const shapeId = value.shapeId ?? (value.point ? undefined : review.shapeIds[0]);
      if (!review.slideId || !author || !shapeId && !value.point) return null;
      const added = invokePeerless(run, { method: 'startCommentThread', args: [review.slideId, {
        author: author.name, ...(author.initials ? { initials: author.initials } : {}), text: value.text, created,
        ...(shapeId ? { shapeId } : {}), ...(value.point ? { xEmu: value.point.xEmu, yEmu: value.point.yEmu } : {}),
      }] });
      return added.then(async (ack) => {
        const made = (ack as PresentationCommandAck & { mutationResult?: { commentId?: string } }).mutationResult?.commentId;
        if (made && !refused(ack)) {
          await loadPeerlessComments(run).catch(() => undefined);
          setPeerlessCommentSelection(run, made);
        }
        return ack;
      });
    }
    case 'replyComment': {
      const value = args as PptxCommandArgs['replyComment'];
      const thread = commentThread(review, value.commentId);
      const author = value.author ?? review.author;
      if (!thread || !author) return null;
      return invokePeerless(run, { method: 'replyToComment', args: [thread.id, { author: author.name,
        ...(author.initials ? { initials: author.initials } : {}), text: value.text, created }] });
    }
    case 'editComment': {
      const value = args as PptxCommandArgs['editComment'];
      if (!review.author) return null;
      return invokePeerless(run, { method: 'setCommentText', args: [value.commentId, value.text, {
        name: review.author.name, ...(review.author.initials ? { initials: review.author.initials } : {}) }] });
    }
    case 'resolveComment': {
      const value = args as PptxCommandArgs['resolveComment'];
      const thread = commentThread(review, value.commentId);
      return thread ? invokePeerless(run, { method: 'setCommentStatus', args: [thread.id, value.resolved] }) : null;
    }
    case 'deleteComment': {
      const value = args as PptxCommandArgs['deleteComment'];
      const id = value?.commentId ?? review.selectedCommentId;
      if (!id) return null;
      return invokePeerless(run, { method: 'removeComment', args: [id] }).then((ack) => {
        if (!refused(ack) && peerlessCommentSelection(run) === id) setPeerlessCommentSelection(run, null);
        return ack;
      });
    }
    default: return null;
  }
}
