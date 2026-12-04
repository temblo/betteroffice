import type { CommentFlavor } from '@betteroffice/pptx';
import { documentGate, reviewGate, writeGate, type PptxCommandEnvironment, type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandArgs, PptxCommandId } from './types';
import type { PptxViewCommentThread } from '../worker/peerlessComments';

/**
 * Who comments are written as.
 * @experimental
 */
export interface PptxCommentAuthor {
  name: string;
  initials?: string;
}

/** The comments, the selection and the author the review commands read. */
export interface PptxReviewEnvironment {
  threads: readonly PptxViewCommentThread[];
  /** Only modern threads can be resolved. */
  flavor: CommentFlavor;
  /** The thread or reply the host or a pin selected. */
  selectedCommentId: string | null;
  author: PptxCommentAuthor | null;
  /** The current slide. */
  slideId: string | null;
  /** The shapes selected on the current slide, the leading one first. */
  shapeIds: readonly string[];
  masterView: boolean;
}

const COMMENT_COMMANDS = new Set<PptxCommandId>(['addComment', 'replyComment', 'editComment', 'resolveComment',
  'deleteComment']);
const FIND_COMMANDS = new Set<PptxCommandId>(['replaceText', 'replaceAll']);
const MAX_COMMENT_CHARS = 1_000_000;
/** The longest query and replacement the worker takes, in UTF-16 units. */
const MAX_QUERY_CHARS = 4096;
const MAX_REPLACEMENT_CHARS = 65_536;
const CONTROL = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function text(value: unknown, empty = false, limit = MAX_COMMENT_CHARS): boolean {
  return typeof value === 'string' && (empty || value.length > 0) && value.length <= limit && !CONTROL.test(value);
}

function author(value: unknown): boolean {
  return value === undefined || isRecord(value) && text(value.name) && (value.name as string).trim().length > 0 &&
    (value.initials === undefined || text(value.initials, true));
}

function optionalId(value: unknown): boolean {
  return value === undefined || typeof value === 'string';
}

function point(value: unknown): boolean {
  return value === undefined || isRecord(value) && Number.isSafeInteger(value.xEmu) && Number.isSafeInteger(value.yEmu);
}

function query(value: unknown): boolean {
  return isRecord(value) && text(value.text, false, MAX_QUERY_CHARS) && !/[\r\n]/u.test(value.text as string) &&
    Object.keys(value).every((key) => ['text', 'matchCase', 'wholeWord', 'includeNotes'].includes(key)) &&
    ['matchCase', 'wholeWord', 'includeNotes'].every((key) => value[key] === undefined || typeof value[key] === 'boolean');
}

function replacement(value: unknown): boolean {
  return text(value, true, MAX_REPLACEMENT_CHARS) && !/[\r\n]/u.test(value as string);
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  switch (id) {
    case 'addComment': return isRecord(args) && text(args.text) && author(args.author) && optionalId(args.shapeId) &&
      point(args.point) && !(args.shapeId !== undefined && args.point !== undefined);
    case 'replyComment': return isRecord(args) && text(args.text) && author(args.author) && optionalId(args.commentId);
    case 'editComment': return isRecord(args) && typeof args.commentId === 'string' && text(args.text);
    case 'resolveComment': return isRecord(args) && typeof args.resolved === 'boolean' && optionalId(args.commentId);
    case 'deleteComment': return args === null || isRecord(args) && optionalId(args.commentId);
    case 'replaceText': return isRecord(args) && isRecord(args.match) && typeof args.match.slideId === 'string' &&
      Number.isSafeInteger(args.match.start) && Number.isSafeInteger(args.match.end) &&
      (args.match.end as number) > (args.match.start as number) && typeof args.match.text === 'string' &&
      replacement(args.replacement);
    case 'replaceAll': return isRecord(args) && query(args.query) && replacement(args.replacement);
    default: return false;
  }
}

/** The thread a command names, or the one holding the selected comment. */
export function commentThread(review: PptxReviewEnvironment, commentId: string | undefined): PptxViewCommentThread | null {
  const id = commentId ?? review.selectedCommentId;
  if (!id) return null;
  return review.threads.find((thread) => thread.id === id || thread.replies.some((reply) => reply.id === id)) ?? null;
}

/** Whether `author` wrote `comment`: the same name and initials, none standing for empty ones. */
function wrote(comment: { author: string; initials: string }, author: PptxCommentAuthor): boolean {
  return comment.author === author.name && comment.initials === (author.initials ?? '');
}

/** The comment or reply `commentId` names. */
function comment(review: PptxReviewEnvironment, commentId: string | undefined) {
  const id = commentId ?? review.selectedCommentId;
  const thread = commentThread(review, id ?? undefined);
  if (!thread || !id) return null;
  return thread.id === id ? thread : thread.replies.find((reply) => reply.id === id) ?? null;
}

/**
 * @internal Gates and values of the comment and find and replace commands; other ids are left to
 * the built-in gate.
 */
export function pptxReviewGates(id: PptxCommandId, args: unknown,
  env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  if (!COMMENT_COMMANDS.has(id) && !FIND_COMMANDS.has(id)) return undefined;
  const review = env.review;
  if (!review) return { gate: documentGate(env) ?? 'unsupported-command' };
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  const write = writeGate(env) ?? reviewGate(env) ?? (review.masterView ? 'master-view' : null);
  switch (id) {
    case 'addComment': {
      const value = args as PptxCommandArgs['addComment'] | undefined;
      const writer = value?.author ?? review.author;
      const anchored = value?.shapeId !== undefined || value?.point !== undefined || review.shapeIds.length > 0;
      return { gate: write ?? (review.slideId ? null : 'slide-required') ?? (writer ? null : 'comment-author-required') ??
        (anchored ? null : 'shape-required') };
    }
    case 'replyComment': {
      const value = args as PptxCommandArgs['replyComment'] | undefined;
      const writer = value?.author ?? review.author;
      return { gate: write ?? (commentThread(review, value?.commentId) ? null : 'comment-required') ??
        (writer ? null : 'comment-author-required') };
    }
    case 'editComment': {
      const value = args as PptxCommandArgs['editComment'] | undefined;
      const found = comment(review, value?.commentId);
      return { gate: write ?? (found ? null : 'comment-required') ?? (review.author ? null : 'comment-author-required') ??
        (wrote(found!, review.author!) ? null : 'not-comment-author') };
    }
    case 'resolveComment': {
      const value = args as PptxCommandArgs['resolveComment'] | undefined;
      const thread = commentThread(review, value?.commentId);
      const evaluation: PptxCommandEvaluation<'resolveComment'> = {
        gate: write ?? (thread ? null : 'comment-required') ?? (review.flavor === 'modern' ? null : 'legacy-comments'),
        value: thread?.resolved ?? null,
        active: thread ? thread.resolved : undefined,
      };
      return evaluation as unknown as PptxCommandEvaluation;
    }
    case 'deleteComment': {
      const value = args as PptxCommandArgs['deleteComment'] | undefined;
      return { gate: write ?? (comment(review, value?.commentId ?? undefined) ? null : 'comment-required') };
    }
    case 'replaceText': {
      const value = args as PptxCommandArgs['replaceText'] | undefined;
      return { gate: write ?? (value?.match.replaceable === false ? 'match-not-replaceable' : null) };
    }
    case 'replaceAll':
      return { gate: write };
    default: return undefined;
  }
}
