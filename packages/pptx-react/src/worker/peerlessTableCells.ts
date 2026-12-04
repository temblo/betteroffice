import type { SlidePrimitive } from '@betteroffice/pptx';

type TablePrimitive = Extract<SlidePrimitive, { kind: 'table' }>;
type TextBoxPrimitive = Extract<SlidePrimitive, { kind: 'textBox' }>;

/** One cell of a laid-out table, in the display list's pixels. */
export interface PeerlessTableCell {
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
  storyId?: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface PeerlessTableCells {
  shapeId: string;
  rows: number;
  columns: number;
  cells: PeerlessTableCell[];
}

export interface PeerlessCellRange {
  firstRow: number;
  firstColumn: number;
  lastRow: number;
  lastColumn: number;
}

function tables(primitives: readonly SlidePrimitive[]): TablePrimitive[] {
  return primitives.filter((primitive): primitive is TablePrimitive => primitive.kind === 'table' && Boolean(primitive.grid));
}

function cellsOf(table: TablePrimitive): PeerlessTableCells | null {
  if (!table.shapeId || !table.grid) return null;
  const cells: PeerlessTableCell[] = [];
  for (const cell of table.grid.cells) {
    const boxes = table.primitives.slice(cell.primitives[0], cell.primitives[1]);
    const box = boxes.find((primitive) => primitive.kind === 'textBox');
    if (!box) continue;
    cells.push({ row: cell.row, column: cell.column, rowSpan: cell.rowSpan, columnSpan: cell.columnSpan,
      ...(box.kind === 'textBox' && box.storyId ? { storyId: box.storyId } : {}), x: box.x, y: box.y, w: box.w, h: box.h });
  }
  return { shapeId: table.shapeId, rows: table.grid.rows, columns: table.grid.columns, cells };
}

/** The laid-out cells of the table `shapeId`. */
export function peerlessTableCells(primitives: readonly SlidePrimitive[], shapeId: string): PeerlessTableCells | null {
  const table = tables(primitives).find((candidate) => candidate.shapeId === shapeId);
  return table ? cellsOf(table) : null;
}

/** The table and cell whose text is `storyId`. */
export function peerlessCellOfStory(primitives: readonly SlidePrimitive[], storyId: string):
  { table: PeerlessTableCells; cell: PeerlessTableCell } | null {
  for (const candidate of tables(primitives)) {
    const table = cellsOf(candidate);
    const cell = table?.cells.find((entry) => entry.storyId === storyId);
    if (table && cell) return { table, cell };
  }
  return null;
}

/** The laid-out text box of `storyId`, also inside a table. */
export function peerlessTextBox(primitives: readonly SlidePrimitive[], storyId: string): TextBoxPrimitive | null {
  for (const primitive of primitives) {
    if (primitive.kind === 'textBox' && primitive.storyId === storyId) return primitive;
    if (primitive.kind === 'table') {
      const found = peerlessTextBox(primitive.primitives, storyId);
      if (found) return found;
    }
  }
  return null;
}

/** The cell under `x`, `y`, or the nearest one to it. */
export function peerlessCellAt(table: PeerlessTableCells, x: number, y: number): PeerlessTableCell | null {
  let best: { cell: PeerlessTableCell; distance: number } | null = null;
  for (const cell of table.cells) {
    const dx = Math.max(cell.x - x, 0, x - (cell.x + cell.w));
    const dy = Math.max(cell.y - y, 0, y - (cell.y + cell.h));
    const distance = Math.hypot(dx, dy);
    if (!best || distance < best.distance) best = { cell, distance };
  }
  return best?.cell ?? null;
}

/** The box around the cells of `range` that start a span. */
export function peerlessRangeBox(table: PeerlessTableCells, range: PeerlessCellRange): { x: number; y: number; w: number; h: number } | null {
  const inside = table.cells.filter((cell) => cell.row >= range.firstRow && cell.row <= range.lastRow &&
    cell.column >= range.firstColumn && cell.column <= range.lastColumn);
  if (!inside.length) return null;
  const left = Math.min(...inside.map((cell) => cell.x));
  const top = Math.min(...inside.map((cell) => cell.y));
  return { x: left, y: top, w: Math.max(...inside.map((cell) => cell.x + cell.w)) - left,
    h: Math.max(...inside.map((cell) => cell.y + cell.h)) - top };
}
