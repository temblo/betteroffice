import { useSyncExternalStore } from 'react';
import { indexHitGeometry, transformedRect } from '@betteroffice/pptx/worker';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import { peerlessCommentSelection, peerlessComments, setPeerlessCommentSelection,
  subscribePeerlessComments, type PptxViewCommentThread } from './peerlessComments';
import { useTranslation } from '../i18n';

const PIN = 24;

/**
 * @internal Where a thread's pin sits on the slide, in display list pixels: the top right of its
 * shape while the slide draws the shape, else the comment's point.
 */
export function commentPinPoint(thread: PptxViewCommentThread, emuToPx: number,
  shapeBounds: (shapeId: string) => { x: number; y: number; width: number; height: number } | null): { x: number; y: number } {
  const anchor = thread.anchor;
  if (anchor.kind === 'shape') {
    const bounds = shapeBounds(anchor.shapeId);
    if (bounds) return { x: bounds.x + bounds.width, y: bounds.y };
  }
  return { x: anchor.xEmu * emuToPx, y: anchor.yEmu * emuToPx };
}

/** @internal The current slide's comment threads as pins a click selects. */
export function PeerlessCommentPins({ run }: { run: PeerlessPresentation }) {
  const { t } = useTranslation();
  const visual = useSyncExternalStore(run.subscribeVisual, run.getVisualSnapshot, run.getVisualSnapshot);
  const threads = useSyncExternalStore((listener) => subscribePeerlessComments(run, listener),
    () => peerlessComments(run), () => peerlessComments(run));
  const selected = useSyncExternalStore((listener) => subscribePeerlessComments(run, listener),
    () => peerlessCommentSelection(run), () => peerlessCommentSelection(run));
  const frame = visual?.view.confirmed;
  const width = run.client.state.size?.width;
  if (!frame || !width) return null;
  const onSlide = threads.filter((thread) => thread.slideId === frame.frame.slideId);
  if (!onSlide.length) return null;
  const geometry = indexHitGeometry(frame.displayList);
  const emuToPx = frame.displayList.width / width;
  const scale = visual.fit.scale;
  const shapeBounds = (shapeId: string) => {
    const hits = geometry.hits.filter((hit) => hit.primitive.shapeId === shapeId);
    if (!hits.length) return null;
    const rects = hits.map((hit) => transformedRect(hit.transforms,
      { x: hit.primitive.x, y: hit.primitive.y, width: hit.primitive.w, height: hit.primitive.h }));
    const x = Math.min(...rects.map((rect) => rect.x));
    const y = Math.min(...rects.map((rect) => rect.y));
    return { x, y, width: Math.max(...rects.map((rect) => rect.x + rect.width)) - x,
      height: Math.max(...rects.map((rect) => rect.y + rect.height)) - y };
  };
  return <div role="group" aria-label={t('comments.pins')} data-testid="pptx-comment-pins"
    style={{ position: 'absolute', left: 0, top: 0, width: 0, height: 0, zIndex: 4 }}>
    {onSlide.map((thread) => {
      const point = commentPinPoint(thread, emuToPx, shapeBounds);
      const active = selected === thread.id || thread.replies.some((reply) => reply.id === selected);
      const left = Math.min(Math.max(point.x * scale - PIN / 2, 0), frame.displayList.width * scale - PIN);
      const top = Math.min(Math.max(point.y * scale - PIN / 2, 0), frame.displayList.height * scale - PIN);
      return <button key={thread.id} type="button" data-testid="pptx-comment-pin" data-comment-id={thread.id}
        aria-pressed={active}
        aria-label={t(thread.resolved ? 'comments.resolvedPin' : 'comments.pin', { author: thread.author })}
        title={thread.author}
        onPointerDown={(event) => event.stopPropagation()}
        onClick={(event) => { event.stopPropagation(); setPeerlessCommentSelection(run, thread.id); }}
        style={{ position: 'absolute', left, top, width: PIN, height: PIN, padding: 0, margin: 0,
          pointerEvents: 'auto', cursor: 'pointer', borderRadius: '50% 50% 50% 0', boxSizing: 'border-box',
          border: active ? '2px solid var(--bo-comment-pin-selected-border, #1d4ed8)' : '1px solid rgba(0, 0, 0, 0.35)',
          background: active ? 'var(--bo-comment-pin-selected, #dbeafe)' : 'var(--bo-comment-pin, #fef3c7)',
          color: 'var(--bo-comment-pin-text, #111827)', opacity: thread.resolved && !active ? 0.55 : 1,
          font: '600 10px/1 var(--bo-comment-font, system-ui, sans-serif)', boxShadow: '0 1px 2px rgba(0, 0, 0, 0.3)' }}>
        {Array.from(thread.initials || thread.author).slice(0, 2).join('')}
      </button>;
    })}
  </div>;
}
