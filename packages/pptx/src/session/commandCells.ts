import type { PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import { findShape } from './commandShapes';
import type {
  AltTextDraft, PictureCropFractions, PictureMedia, ShapeSnapshot, SlideSnapshot, TableAxis, TableBorderDraft, TableCellRange,
  TableDraft, TableStyleOptions,
} from '../types';

export const PICTURE_CONTENT_TYPES = ['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp', 'image/svg+xml'];
export const TABLE_BORDER_EDGES = ['all', 'outside', 'inside', 'none', 'top', 'bottom', 'left', 'right', 'insideHorizontal', 'insideVertical'];
const TABLE_STYLE_FLAGS = ['firstRow', 'lastRow', 'firstCol', 'lastCol', 'bandRow', 'bandCol'];
const MAX_NEW_TABLE_SIDE = 75;
const MAX_PICTURE_BASE64 = 4 * Math.ceil(8 * 1024 * 1024 / 3);

interface TableCellJson {
  gridSpan?: number;
  rowSpan?: number;
  merged?: boolean;
}

/** The parts of a table graphic the command checks read. */
export interface TableGraphic {
  type: 'table';
  grid: number[];
  rows: { height: number; cells: TableCellJson[] }[];
  properties?: Partial<Record<'firstRow' | 'lastRow' | 'firstCol' | 'lastCol' | 'bandRow' | 'bandCol', boolean>>;
}

export function tableGraphic(shape: ShapeSnapshot | null | undefined): TableGraphic | null {
  const graphic = shape?.graphic as Partial<TableGraphic> | null | undefined;
  return graphic?.type === 'table' && Array.isArray(graphic.grid) && graphic.grid.length > 0 && Array.isArray(graphic.rows) &&
    graphic.rows.every((row) => Array.isArray(row?.cells) && row.cells.length === graphic.grid!.length)
    ? graphic as TableGraphic : null;
}

function plainObject(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function index(value: unknown): value is number {
  return Number.isSafeInteger(value) && (value as number) >= 0;
}

export function validCellRange(value: unknown, table: TableGraphic): value is TableCellRange {
  return plainObject(value, ['firstRow', 'firstColumn', 'lastRow', 'lastColumn']) &&
    ['firstRow', 'firstColumn', 'lastRow', 'lastColumn'].every((key) => index(value[key])) &&
    Math.max(value.firstRow as number, value.lastRow as number) < table.rows.length &&
    Math.max(value.firstColumn as number, value.lastColumn as number) < table.grid.length;
}

/** The cell whose merge covers `row`, `column`, and the rows and columns it spans. */
export function mergeOrigin(table: TableGraphic, row: number, column: number): { row: number; column: number; rows: number; columns: number } {
  for (let r = row; r >= 0; r--) {
    for (let c = column; c >= 0; c--) {
      const cell = table.rows[r]!.cells[c]!;
      if (cell.merged) continue;
      const rows = Math.max(cell.rowSpan ?? 1, 1);
      const columns = Math.max(cell.gridSpan ?? 1, 1);
      if (r + rows > row && c + columns > column) return { row: r, column: c, rows, columns };
    }
  }
  return { row, column, rows: 1, columns: 1 };
}

/** `range` normalized and grown to hold every merge it touches. */
export function expandedRange(table: TableGraphic, range: TableCellRange): TableCellRange {
  let next = {
    firstRow: Math.min(range.firstRow, range.lastRow), firstColumn: Math.min(range.firstColumn, range.lastColumn),
    lastRow: Math.max(range.firstRow, range.lastRow), lastColumn: Math.max(range.firstColumn, range.lastColumn),
  };
  for (;;) {
    const grown = { ...next };
    for (let row = next.firstRow; row <= next.lastRow; row++) {
      for (let column = next.firstColumn; column <= next.lastColumn; column++) {
        const origin = mergeOrigin(table, row, column);
        grown.firstRow = Math.min(grown.firstRow, origin.row);
        grown.firstColumn = Math.min(grown.firstColumn, origin.column);
        grown.lastRow = Math.max(grown.lastRow, origin.row + origin.rows - 1);
        grown.lastColumn = Math.max(grown.lastColumn, origin.column + origin.columns - 1);
      }
    }
    if (grown.firstRow === next.firstRow && grown.firstColumn === next.firstColumn &&
      grown.lastRow === next.lastRow && grown.lastColumn === next.lastColumn) return next;
    next = grown;
  }
}

export function validCrop(value: unknown): value is PictureCropFractions {
  if (!plainObject(value, ['left', 'top', 'right', 'bottom'])) return false;
  const edges = ['left', 'top', 'right', 'bottom'].map((key) => value[key]);
  return edges.every((edge) => typeof edge === 'number' && Number.isFinite(edge) && edge >= 0 && edge < 1) &&
    (value.left as number) + (value.right as number) <= 0.99 && (value.top as number) + (value.bottom as number) <= 0.99;
}

function validBorder(value: unknown): value is TableBorderDraft {
  return plainObject(value, ['edges', 'color', 'widthPt']) && typeof value.edges === 'string' &&
    TABLE_BORDER_EDGES.includes(value.edges) &&
    (value.color === undefined || typeof value.color === 'string' && /^#[0-9a-f]{6}$/i.test(value.color)) &&
    (value.widthPt === undefined || typeof value.widthPt === 'number' && Number.isFinite(value.widthPt) &&
      value.widthPt >= 0 && value.widthPt <= 1000);
}

/**
 * The invocation of a table or picture method, `null` for a refused one, `undefined` for other
 * methods. Arguments are checked against the deck as it is, so the engine refuses none of them.
 */
export function prepareCellsAndPictures(handle: PresentationHandle, slide: SlideSnapshot, mutation: PresentationCommandMutation,
  text: (value: unknown, limit?: number) => value is string): (() => unknown) | null | undefined {
  const { method, args } = mutation;
  if (method === 'addTable') {
    const draft: unknown = args[1];
    if (args.length !== 2 || !plainObject(draft, ['name', 'rect', 'rows', 'columns', 'cells'])) return null;
    const { name, rect, rows, columns, cells } = draft;
    const side = (value: unknown): value is number => Number.isSafeInteger(value) && (value as number) >= 1 &&
      (value as number) <= MAX_NEW_TABLE_SIDE;
    if (!side(rows) || !side(columns) || name !== undefined && !text(name, 1024) ||
      rect !== undefined && !(plainObject(rect, ['x', 'y', 'width', 'height']) &&
        ['x', 'y'].every((key) => Number.isSafeInteger(rect[key])) &&
        Number.isSafeInteger(rect.width) && (rect.width as number) >= columns &&
        Number.isSafeInteger(rect.height) && (rect.height as number) >= rows) ||
      cells !== undefined && !(Array.isArray(cells) && cells.length <= rows && cells.every((row) => Array.isArray(row) &&
        row.length <= columns && row.every((cell) => text(cell, 16000) && !/[\r\n]/.test(cell))))) return null;
    return () => handle.addTable(slide.id, draft as unknown as TableDraft);
  }
  const tableMethods = ['setTableCellFill', 'setTableCellBorders', 'mergeTableCells', 'splitTableCell', 'distributeTable',
    'setTableStyleOptions'];
  const pictureMethods = ['setPictureCrop', 'replacePicture', 'resetPicture', 'setShapeAltText'];
  if (!tableMethods.includes(method) && !pictureMethods.includes(method)) return undefined;
  const shapeId: unknown = args[1];
  const shape = typeof shapeId === 'string' ? findShape(slide.shapes, shapeId) : null;
  if (!shape) return null;
  if (pictureMethods.includes(method)) {
    const value: unknown = args[2];
    switch (method) {
      case 'setShapeAltText': {
        if (args.length !== 3 || !plainObject(value, ['title', 'description', 'decorative']) ||
          value.title !== undefined && !text(value.title, 16000) ||
          value.description !== undefined && !text(value.description, 16000) ||
          value.decorative !== undefined && typeof value.decorative !== 'boolean') return null;
        return () => handle.setShapeAltText(slide.id, shape.id, value as AltTextDraft);
      }
      case 'setPictureCrop':
        return shape.kind === 'picture' && args.length === 3 && validCrop(value)
          ? () => handle.setPictureCrop(slide.id, shape.id, value) : null;
      case 'replacePicture':
        return shape.kind === 'picture' && args.length === 3 && plainObject(value, ['contentType', 'mediaBase64']) &&
          typeof value.contentType === 'string' && PICTURE_CONTENT_TYPES.includes(value.contentType) &&
          typeof value.mediaBase64 === 'string' && value.mediaBase64.length > 0 &&
          value.mediaBase64.length <= MAX_PICTURE_BASE64 && /^[A-Za-z0-9+/]+={0,2}$/.test(value.mediaBase64)
          ? () => handle.replacePicture(slide.id, shape.id, value as unknown as PictureMedia) : null;
      default:
        return shape.kind === 'picture' && args.length <= 3 && (value === undefined || typeof value === 'boolean')
          ? () => handle.resetPicture(slide.id, shape.id, value === true) : null;
    }
  }
  const table = tableGraphic(shape);
  if (!table) return null;
  switch (method) {
    case 'setTableCellFill': {
      const [, , range, color] = args as unknown[];
      return args.length === 4 && validCellRange(range, table) &&
        (color === null || typeof color === 'string' && /^#[0-9a-f]{6}$/i.test(color))
        ? () => handle.setTableCellFill(slide.id, shape.id, range, color as string | null) : null;
    }
    case 'setTableCellBorders': {
      const [, , range, border] = args as unknown[];
      return args.length === 4 && validCellRange(range, table) && validBorder(border)
        ? () => handle.setTableCellBorders(slide.id, shape.id, range, border) : null;
    }
    case 'mergeTableCells': {
      const range: unknown = args[2];
      if (args.length !== 3 || !validCellRange(range, table)) return null;
      const grown = expandedRange(table, range);
      return grown.firstRow === grown.lastRow && grown.firstColumn === grown.lastColumn ? null
        : () => handle.mergeTableCells(slide.id, shape.id, range);
    }
    case 'splitTableCell': {
      const [, , row, column] = args as unknown[];
      if (args.length !== 4 || !index(row) || !index(column) || row >= table.rows.length || column >= table.grid.length) return null;
      const origin = mergeOrigin(table, row, column);
      return origin.rows > 1 || origin.columns > 1 ? () => handle.splitTableCell(slide.id, shape.id, row, column) : null;
    }
    case 'distributeTable': {
      const [, , axis, range] = args as unknown[];
      if (args.length < 3 || args.length > 4 || axis !== 'rows' && axis !== 'columns' ||
        range !== undefined && !validCellRange(range, table)) return null;
      const grown = range === undefined ? null : expandedRange(table, range as TableCellRange);
      const lines = axis === 'rows'
        ? grown ? grown.lastRow - grown.firstRow + 1 : table.rows.length
        : grown ? grown.lastColumn - grown.firstColumn + 1 : table.grid.length;
      return lines >= 2 ? () => handle.distributeTable(slide.id, shape.id, axis as TableAxis, range as TableCellRange | undefined) : null;
    }
    default: {
      const options: unknown = args[2];
      return args.length === 3 && plainObject(options, TABLE_STYLE_FLAGS) && Object.keys(options).length > 0 &&
        Object.values(options).every((flag) => typeof flag === 'boolean')
        ? () => handle.setTableStyleOptions(slide.id, shape.id, options as TableStyleOptions) : null;
    }
  }
}
