import type { PresentationCommandObjectSelection } from '@betteroffice/pptx/worker';
import { useSyncExternalStore } from 'react';
import { handleAnchor, RESIZE_HANDLES, resizeCursor, type SlidePoint } from '../interactions';
import type { PeerlessShapePreviewStore } from './usePeerlessShapeGestures';
import type { PeerlessArrangePreviewStore } from './usePeerlessArrangeGestures';
import { useTranslation } from '../i18n';

const ACCENT = '#2563eb';
const ROTATE_HANDLE_OFFSET = 22;

type Frame = { x: number; y: number; width: number; height: number };

export function PeerlessResizeHandles({ bounds, scale, readOnly, canResize }: {
  bounds: Frame;
  scale: number;
  readOnly: boolean;
  canResize: boolean;
}) {
  const { t } = useTranslation();
  if (readOnly || !canResize) return null;
  return RESIZE_HANDLES.map((handle) => {
    const point = handleAnchor(bounds, handle);
    return <span key={handle} data-testid={`pptx-resize-${handle}`} data-pptx-resize={handle}
      role="img" aria-label={t(`objects.resize.${handle}`)}
      style={{ position: 'absolute', zIndex: 4, pointerEvents: 'auto',
        left: point.x * scale - 4, top: point.y * scale - 4,
        width: 8, height: 8, borderRadius: '50%', border: `1px solid ${ACCENT}`, background: '#fff',
        boxSizing: 'border-box', cursor: resizeCursor(handle), touchAction: 'none' }} />;
  });
}

/** The shape's own frame in canvas pixels, before it is turned. */
export function selectionFrame(selection: PresentationCommandObjectSelection): Frame {
  const { rect, units } = selection;
  return rect && !selection.parentId
    ? { x: rect.x / units.x, y: rect.y / units.y, width: rect.width / units.x, height: rect.height / units.y }
    : selection.bounds;
}

/** A line's two ends in canvas pixels: where it starts and where its end is drawn. */
export function lineEnds(selection: PresentationCommandObjectSelection, frame = selectionFrame(selection)): [SlidePoint, SlidePoint] {
  const left = frame.x;
  const right = frame.x + frame.width;
  const top = frame.y;
  const bottom = frame.y + frame.height;
  const start = { x: selection.flipH ? right : left, y: selection.flipV ? bottom : top };
  const end = { x: selection.flipH ? left : right, y: selection.flipV ? top : bottom };
  const turn = ((selection.rotationDeg ?? 0) * Math.PI) / 180;
  if (!turn) return [start, end];
  const center = { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 };
  const turned = (point: SlidePoint) => ({
    x: center.x + (point.x - center.x) * Math.cos(turn) - (point.y - center.y) * Math.sin(turn),
    y: center.y + (point.x - center.x) * Math.sin(turn) + (point.y - center.y) * Math.cos(turn),
  });
  return [turned(start), turned(end)];
}

function Outline({ frame, scale, rotation, dashed = false }: { frame: Frame; scale: number; rotation: number; dashed?: boolean }) {
  return <div data-testid="pptx-shape-selection" style={{ position: 'absolute', pointerEvents: 'none',
    left: frame.x * scale, top: frame.y * scale,
    width: Math.max(1, frame.width * scale), height: Math.max(1, frame.height * scale),
    border: `${dashed ? 1 : 2}px ${dashed ? 'dashed' : 'solid'} ${ACCENT}`, boxSizing: 'border-box',
    ...(rotation ? { transform: `rotate(${rotation}deg)`, transformOrigin: 'center' } : {}) }} />;
}

function EndHandle({ point, scale, which, label }: { point: SlidePoint; scale: number; which: 'start' | 'end'; label: string }) {
  return <span data-testid={`pptx-line-${which}`} data-pptx-end={which} role="img" aria-label={label}
    style={{ position: 'absolute', zIndex: 4, pointerEvents: 'auto', left: point.x * scale - 5, top: point.y * scale - 5,
      width: 10, height: 10, borderRadius: '50%', border: `1px solid ${ACCENT}`, background: '#fff',
      boxSizing: 'border-box', cursor: 'crosshair', touchAction: 'none' }} />;
}

/** Where a marquee drag reaches, in canvas pixels. */
export function PeerlessMarquee({ arrange, scale }: { arrange: PeerlessArrangePreviewStore; scale: number }) {
  const preview = useSyncExternalStore(arrange.subscribe, arrange.getSnapshot, arrange.getSnapshot);
  const area = preview?.marquee;
  if (!area) return null;
  return <div data-testid="pptx-marquee" style={{ position: 'absolute', pointerEvents: 'none', zIndex: 5,
    left: area.x * scale, top: area.y * scale, width: area.width * scale, height: area.height * scale,
    border: `1px solid ${ACCENT}`, background: 'rgba(37, 99, 235, 0.08)', boxSizing: 'border-box' }} />;
}

export function PeerlessShapeOverlay({ selection, preview: previews, arrange, scale, readOnly }: {
  selection: PresentationCommandObjectSelection; preview: PeerlessShapePreviewStore;
  arrange?: PeerlessArrangePreviewStore; scale: number; readOnly: boolean;
}) {
  const { t } = useTranslation();
  const preview = useSyncExternalStore(previews.subscribe, previews.getSnapshot, previews.getSnapshot);
  const noArrange = (): null => null;
  const arranged = useSyncExternalStore(arrange?.subscribe ?? (() => () => {}), arrange?.getSnapshot ?? noArrange,
    arrange?.getSnapshot ?? noArrange);
  if (selection.members?.length) {
    const delta = arranged?.delta ?? { x: 0, y: 0 };
    return <>{selection.members.map((member) => {
      const frame = member.rect && !selection.parentId
        ? { x: member.rect.x / selection.units.x, y: member.rect.y / selection.units.y,
          width: member.rect.width / selection.units.x, height: member.rect.height / selection.units.y }
        : member.bounds;
      return <Outline key={member.shapeId} frame={{ ...frame, x: frame.x + delta.x, y: frame.y + delta.y }} scale={scale}
        rotation={member.rect && !selection.parentId ? member.rotationDeg ?? 0 : 0} />;
    })}</>;
  }
  let frame = selectionFrame(selection);
  const previewed = preview?.token === selection.token ? preview : null;
  if (previewed?.frame) frame = previewed.frame;
  else if (previewed) frame = { ...frame, x: frame.x + previewed.bounds.x - selection.bounds.x,
    y: frame.y + previewed.bounds.y - selection.bounds.y };
  const rotation = arranged?.rotation ?? (selection.parentId ? 0 : selection.rotationDeg ?? 0);
  const interactive = !readOnly && selection.canResize;
  if (selection.line && !selection.parentId) {
    const [start, end] = arranged?.line ? [arranged.line.start, arranged.line.end] : lineEnds(selection, frame);
    const box = { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y) };
    return <>
      <svg data-testid="pptx-line-selection" style={{ position: 'absolute', pointerEvents: 'none', overflow: 'visible',
        left: box.x * scale, top: box.y * scale, width: 1, height: 1 }}>
        <line x1={(start.x - box.x) * scale} y1={(start.y - box.y) * scale} x2={(end.x - box.x) * scale} y2={(end.y - box.y) * scale}
          stroke={ACCENT} strokeWidth={1} strokeDasharray="4 3" />
      </svg>
      {interactive && <EndHandle point={start} scale={scale} which="start" label={t('objects.lineStart')} />}
      {interactive && <EndHandle point={end} scale={scale} which="end" label={t('objects.lineEnd')} />}
    </>;
  }
  if (!rotation) {
    const bounds = previewed?.frame ?? previewed?.bounds ?? selection.bounds;
    return <>
      <Outline frame={bounds} scale={scale} rotation={0} />
      <PeerlessResizeHandles bounds={bounds} scale={scale} readOnly={readOnly} canResize={selection.canResize} />
      {interactive && <RotateHandle left={(bounds.x + bounds.width / 2) * scale} top={bounds.y * scale} label={t('objects.rotate')} />}
    </>;
  }
  return <div data-testid="pptx-shape-frame" style={{ position: 'absolute', pointerEvents: 'none',
    left: frame.x * scale, top: frame.y * scale,
    width: Math.max(1, frame.width * scale), height: Math.max(1, frame.height * scale),
    ...(rotation ? { transform: `rotate(${rotation}deg)`, transformOrigin: 'center' } : {}) }}>
    <Outline frame={{ x: 0, y: 0, width: frame.width, height: frame.height }} scale={scale} rotation={0} />
    <PeerlessResizeHandles bounds={{ x: 0, y: 0, width: frame.width, height: frame.height }} scale={scale}
      readOnly={readOnly} canResize={selection.canResize} />
    {interactive && <RotateHandle left={frame.width * scale / 2} top={0} label={t('objects.rotate')} />}
  </div>;
}

/** A stem up from the frame's top center and the knob that turns the shape. */
function RotateHandle({ left, top, label }: { left: number; top: number; label: string }) {
  return <>
    <span aria-hidden="true" style={{ position: 'absolute', pointerEvents: 'none', left,
      top: top - ROTATE_HANDLE_OFFSET, width: 1, height: ROTATE_HANDLE_OFFSET, background: ACCENT }} />
    <span data-testid="pptx-rotate" data-pptx-rotate="" role="img" aria-label={label}
      style={{ position: 'absolute', zIndex: 4, pointerEvents: 'auto', left: left - 6,
        top: top - ROTATE_HANDLE_OFFSET - 12, width: 12, height: 12, borderRadius: '50%', border: `1px solid ${ACCENT}`,
        background: '#fff', boxSizing: 'border-box', cursor: 'grab', touchAction: 'none' }} />
  </>;
}
