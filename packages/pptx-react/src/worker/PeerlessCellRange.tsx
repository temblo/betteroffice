import type { SlidePrimitive } from '@betteroffice/pptx';
import type { PresentationCommandSelected, PresentationCommandTableState } from '@betteroffice/pptx/worker';
import { peerlessRangeBox, peerlessTableCells } from './peerlessTableCells';

/** A tint over the table cells `selectTableCells` selected. */
export function PeerlessCellRange({ primitives, table, slideId, selection, scale, label }: {
  primitives: readonly SlidePrimitive[];
  table: PresentationCommandTableState | null;
  slideId: string;
  selection: PresentationCommandSelected | null;
  scale: number;
  label: string;
}) {
  if (!table?.cells || !table.range || selection?.slideId !== slideId) return null;
  const cells = peerlessTableCells(primitives, table.shapeId);
  const box = cells ? peerlessRangeBox(cells, table.range) : null;
  if (!box) return null;
  return <div data-testid="pptx-cell-range" role="img" aria-label={label}
    data-range={`${table.range.firstRow},${table.range.firstColumn},${table.range.lastRow},${table.range.lastColumn}`}
    style={{ position: 'absolute', zIndex: 3, pointerEvents: 'none', boxSizing: 'border-box',
      left: box.x * scale, top: box.y * scale, width: box.w * scale, height: box.h * scale,
      background: 'rgba(37, 99, 235, 0.18)', border: '2px solid #2563eb' }} />;
}
