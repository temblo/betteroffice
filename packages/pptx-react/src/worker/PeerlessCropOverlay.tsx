import type { SlidePrimitive } from '@betteroffice/pptx';
import type { PresentationCommandObjectSelection } from '@betteroffice/pptx/worker';
import { useEffect, useMemo, useRef, useState, type PointerEvent } from 'react';
import { RESIZE_HANDLES, resizeCursor } from '../interactions';
import type { PptxPictureCrop } from '../commands/types';
import { useTranslation } from '../i18n';
import { selectionFrame } from './PeerlessShapeOverlay';

const ACCENT = '#2563eb';
/** The least of the image a crop keeps on each axis. */
const MIN_KEPT = 0.01;

type Handle = (typeof RESIZE_HANDLES)[number];

/** `crop` with `handle` dragged by `dx`, `dy` fractions of the whole image, each edge kept in range. */
export function draggedCrop(crop: PptxPictureCrop, handle: Handle, dx: number, dy: number): PptxPictureCrop {
  const next = { ...crop };
  const clamp = (value: number, max: number) => Math.round(Math.min(Math.max(value, 0), max) * 100_000) / 100_000;
  if (handle.includes('w')) next.left = clamp(crop.left + dx, 1 - crop.right - MIN_KEPT);
  if (handle.includes('e')) next.right = clamp(crop.right - dx, 1 - next.left - MIN_KEPT);
  if (handle.includes('n')) next.top = clamp(crop.top + dy, 1 - crop.bottom - MIN_KEPT);
  if (handle.includes('s')) next.bottom = clamp(crop.bottom - dy, 1 - next.top - MIN_KEPT);
  return next;
}

function sameCrop(a: PptxPictureCrop, b: PptxPictureCrop): boolean {
  return (['left', 'top', 'right', 'bottom'] as const).every((edge) => Math.abs(a[edge] - b[edge]) < 1e-6);
}

function findImage(primitives: readonly SlidePrimitive[], shapeId: string): Extract<SlidePrimitive, { kind: 'image' }> | null {
  for (const primitive of primitives) {
    if (primitive.kind === 'image' && primitive.shapeId === shapeId) return primitive;
  }
  return null;
}

/** An object URL of the picture's whole image, while the overlay shows. */
function useImageUrl(primitives: readonly SlidePrimitive[], shapeId: string, bytes: (assetId: string) => ArrayBuffer | undefined): string | null {
  const assetId = findImage(primitives, shapeId)?.assetId;
  const data = assetId ? bytes(assetId) : undefined;
  const url = useMemo(() => data && typeof URL.createObjectURL === 'function' ? URL.createObjectURL(new Blob([data])) : null, [data]);
  useEffect(() => () => { if (url) URL.revokeObjectURL(url); }, [url]);
  return url;
}

/**
 * Crop handles on a selected picture: the part of its image the crop keeps, and the parts it cuts
 * away dimmed around it. Enter or a press outside applies the crop, Escape leaves it as it was.
 */
export function PeerlessCropOverlay({ selection, crop, primitives, mediaBytes, scale, onCommit, onCancel }: {
  selection: PresentationCommandObjectSelection;
  crop: PptxPictureCrop;
  primitives: readonly SlidePrimitive[];
  mediaBytes(assetId: string): ArrayBuffer | undefined;
  scale: number;
  onCommit(crop: PptxPictureCrop): void;
  onCancel(): void;
}) {
  const { t } = useTranslation();
  const [draft, setDraft] = useState(crop);
  const root = useRef<HTMLDivElement>(null);
  const drag = useRef<{ pointerId: number; handle: Handle; x: number; y: number; start: PptxPictureCrop } | null>(null);
  const latest = useRef({ draft, crop, onCommit, onCancel });
  latest.current = { draft, crop, onCommit, onCancel };
  const image = useImageUrl(primitives, selection.shapeId, mediaBytes);
  const frame = selectionFrame(selection);
  const rotation = selection.rotationDeg ?? 0;
  const fullWidth = frame.width / Math.max(1 - crop.left - crop.right, MIN_KEPT);
  const fullHeight = frame.height / Math.max(1 - crop.top - crop.bottom, MIN_KEPT);
  const imageX = -crop.left * fullWidth;
  const imageY = -crop.top * fullHeight;
  const kept = { x: imageX + draft.left * fullWidth, y: imageY + draft.top * fullHeight,
    width: (1 - draft.left - draft.right) * fullWidth, height: (1 - draft.top - draft.bottom) * fullHeight };

  useEffect(() => {
    const finish = (apply: boolean) => {
      const { draft: current, crop: original, onCommit: commit, onCancel: cancel } = latest.current;
      if (apply && !sameCrop(current, original)) commit(current);
      else cancel();
    };
    const keys = (event: KeyboardEvent) => {
      if (event.key !== 'Enter' && event.key !== 'Escape') return;
      event.preventDefault();
      event.stopPropagation();
      finish(event.key === 'Enter');
    };
    const press = (event: globalThis.PointerEvent) => {
      if (root.current && event.target instanceof Node && root.current.contains(event.target)) return;
      finish(true);
    };
    window.addEventListener('keydown', keys, true);
    document.addEventListener('pointerdown', press, true);
    return () => {
      window.removeEventListener('keydown', keys, true);
      document.removeEventListener('pointerdown', press, true);
    };
  }, []);

  const startDrag = (handle: Handle) => (event: PointerEvent<HTMLSpanElement>) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    drag.current = { pointerId: event.pointerId, handle, x: event.clientX, y: event.clientY, start: draft };
    event.currentTarget.setPointerCapture?.(event.pointerId);
  };
  const moveDrag = (event: PointerEvent<HTMLSpanElement>) => {
    const current = drag.current;
    if (!current || current.pointerId !== event.pointerId) return;
    event.preventDefault();
    event.stopPropagation();
    const turn = (-rotation * Math.PI) / 180;
    const dx = event.clientX - current.x;
    const dy = event.clientY - current.y;
    let x = dx * Math.cos(turn) - dy * Math.sin(turn);
    let y = dx * Math.sin(turn) + dy * Math.cos(turn);
    if (selection.flipH) x = -x;
    if (selection.flipV) y = -y;
    setDraft(draggedCrop(current.start, current.handle, x / scale / fullWidth, y / scale / fullHeight));
  };
  const endDrag = (event: PointerEvent<HTMLSpanElement>) => {
    if (drag.current?.pointerId !== event.pointerId) return;
    event.stopPropagation();
    drag.current = null;
    event.currentTarget.releasePointerCapture?.(event.pointerId);
  };

  const px = (value: number) => value * scale;
  const flips = `${selection.flipH ? ' scaleX(-1)' : ''}${selection.flipV ? ' scaleY(-1)' : ''}`;
  const transform = `${rotation ? `rotate(${rotation}deg)` : ''}${flips}`.trim();
  const picture = (left: number, top: number, opacity: number) => image
    ? <img src={image} alt="" draggable={false} style={{ position: 'absolute', left: px(left), top: px(top),
      width: px(fullWidth), height: px(fullHeight), opacity, pointerEvents: 'none', maxWidth: 'none' }} />
    : <div style={{ position: 'absolute', left: px(left), top: px(top), width: px(fullWidth), height: px(fullHeight),
      background: opacity < 1 ? 'rgba(15, 23, 42, 0.25)' : 'transparent', pointerEvents: 'none' }} />;
  return <div ref={root} data-testid="pptx-crop" role="group" aria-label={t('objects.crop.area')}
    style={{ position: 'absolute', zIndex: 4, pointerEvents: 'none', overflow: 'visible',
      left: px(frame.x), top: px(frame.y), width: px(frame.width), height: px(frame.height),
      ...(transform ? { transform, transformOrigin: 'center' } : {}) }}>
    <div data-testid="pptx-crop-image" style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }}>
      {picture(imageX, imageY, 0.4)}
    </div>
    <div data-testid="pptx-crop-kept" style={{ position: 'absolute', overflow: 'hidden', boxSizing: 'border-box',
      left: px(kept.x), top: px(kept.y), width: Math.max(1, px(kept.width)), height: Math.max(1, px(kept.height)),
      border: `2px solid ${ACCENT}` }}>
      {picture(imageX - kept.x, imageY - kept.y, 1)}
    </div>
    {RESIZE_HANDLES.map((handle) => {
      const x = kept.x + (handle.includes('w') ? 0 : handle.includes('e') ? kept.width : kept.width / 2);
      const y = kept.y + (handle.includes('n') ? 0 : handle.includes('s') ? kept.height : kept.height / 2);
      const corner = handle.length === 2;
      return <span key={handle} data-testid={`pptx-crop-${handle}`} data-pptx-crop={handle} role="img"
        aria-label={t(`objects.crop.${handle}`)}
        onPointerDown={startDrag(handle)} onPointerMove={moveDrag} onPointerUp={endDrag} onPointerCancel={endDrag}
        style={{ position: 'absolute', zIndex: 5, pointerEvents: 'auto', touchAction: 'none',
          left: px(x) - (corner ? 6 : handle === 'n' || handle === 's' ? 9 : 2),
          top: px(y) - (corner ? 6 : handle === 'e' || handle === 'w' ? 9 : 2),
          width: corner ? 12 : handle === 'n' || handle === 's' ? 18 : 4,
          height: corner ? 12 : handle === 'e' || handle === 'w' ? 18 : 4,
          background: '#111827', border: '1px solid #fff', boxSizing: 'border-box', cursor: resizeCursor(handle) }} />;
    })}
  </div>;
}
