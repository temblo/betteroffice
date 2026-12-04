import type { TableBorderEdges } from '@betteroffice/pptx';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { documentGate, reviewGate, slideGate, writeGate, type PptxCommandChoice, type PptxCommandEnvironment,
  type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandArgs, PptxCommandId, PptxTableStyleFlags } from './types';

const CELL_COMMANDS = new Set<PptxCommandId>(['insertTable', 'tableCellFill', 'tableBorders', 'mergeCells', 'splitCell',
  'tableDistribute', 'tableStyleOptions', 'cropPicture', 'replaceImage', 'resetPicture', 'altText', 'chartData']);
export const MAX_NEW_TABLE_SIDE = 75;
export const MAX_CELL_BORDER_POINTS = 1000;
/** Table sizes a picker offers, as PowerPoint's first rows of its grid. */
export const TABLE_SIZES: readonly { rows: number; columns: number }[] = [
  { rows: 2, columns: 2 }, { rows: 3, columns: 3 }, { rows: 4, columns: 4 }, { rows: 3, columns: 5 }, { rows: 5, columns: 5 },
];
export const BORDER_EDGES: readonly { edges: TableBorderEdges; labelKey: TranslationKey }[] = [
  { edges: 'all', labelKey: 'toolbar.borderEdges.all' },
  { edges: 'outside', labelKey: 'toolbar.borderEdges.outside' },
  { edges: 'inside', labelKey: 'toolbar.borderEdges.inside' },
  { edges: 'none', labelKey: 'toolbar.borderEdges.none' },
  { edges: 'top', labelKey: 'toolbar.borderEdges.top' },
  { edges: 'bottom', labelKey: 'toolbar.borderEdges.bottom' },
  { edges: 'left', labelKey: 'toolbar.borderEdges.left' },
  { edges: 'right', labelKey: 'toolbar.borderEdges.right' },
  { edges: 'insideHorizontal', labelKey: 'toolbar.borderEdges.insideHorizontal' },
  { edges: 'insideVertical', labelKey: 'toolbar.borderEdges.insideVertical' },
];
export const TABLE_STYLE_FLAGS: readonly { flag: keyof PptxTableStyleFlags; labelKey: TranslationKey }[] = [
  { flag: 'firstRow', labelKey: 'toolbar.tableStyle.firstRow' },
  { flag: 'bandRow', labelKey: 'toolbar.tableStyle.bandRow' },
  { flag: 'lastRow', labelKey: 'toolbar.tableStyle.lastRow' },
  { flag: 'firstCol', labelKey: 'toolbar.tableStyle.firstCol' },
  { flag: 'lastCol', labelKey: 'toolbar.tableStyle.lastCol' },
  { flag: 'bandCol', labelKey: 'toolbar.tableStyle.bandCol' },
];

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function hex(value: unknown): value is string {
  return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
}

function fraction(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value < 1;
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  switch (id) {
    case 'insertTable':
      return isRecord(args) && [args.rows, args.columns].every((side) => Number.isSafeInteger(side) &&
        (side as number) >= 1 && (side as number) <= MAX_NEW_TABLE_SIDE);
    case 'tableCellFill':
      return isRecord(args) && (args.color === null || hex(args.color));
    case 'tableBorders':
      return isRecord(args) && BORDER_EDGES.some((entry) => entry.edges === args.edges) &&
        (args.color === undefined || hex(args.color)) &&
        (args.widthPt === undefined || typeof args.widthPt === 'number' && Number.isFinite(args.widthPt) &&
          args.widthPt >= 0 && args.widthPt <= MAX_CELL_BORDER_POINTS);
    case 'tableDistribute':
      return isRecord(args) && (args.axis === 'rows' || args.axis === 'columns');
    case 'tableStyleOptions':
      return isRecord(args) && Object.keys(args).length > 0 &&
        Object.entries(args).every(([key, flag]) => TABLE_STYLE_FLAGS.some((entry) => entry.flag === key) && typeof flag === 'boolean');
    case 'cropPicture':
      return args === null || isRecord(args) && isRecord(args.crop) &&
        ['left', 'top', 'right', 'bottom'].every((edge) => fraction((args.crop as Record<string, unknown>)[edge])) &&
        (args.crop.left as number) + (args.crop.right as number) <= 0.99 && (args.crop.top as number) + (args.crop.bottom as number) <= 0.99;
    case 'replaceImage':
      return args === null || isRecord(args) && typeof args.contentType === 'string' && args.bytes instanceof ArrayBuffer &&
        args.bytes.byteLength > 0 && args.bytes.byteLength <= 8 * 1024 * 1024;
    case 'resetPicture':
      return isRecord(args) && typeof args.size === 'boolean';
    case 'altText':
      return isRecord(args) && Object.entries(args).every(([key, value]) =>
        key === 'decorative' ? typeof value === 'boolean' : (key === 'title' || key === 'description') && typeof value === 'string');
    case 'chartData':
      return isRecord(args) && isRecord(args.table) && Array.isArray(args.table.categories) && Array.isArray(args.table.series);
    default:
      return args === null;
  }
}

function tableGate(env: PptxCommandEnvironment) {
  return writeGate(env) ?? reviewGate(env) ?? (env.table ? null : 'table-required');
}

function pictureGate(env: PptxCommandEnvironment) {
  return writeGate(env) ?? reviewGate(env) ?? (env.shape?.picture ? null : 'picture-required');
}

/** The cells the table commands act on: the selected ones, or the caret's. */
export function commandCellRange(table: NonNullable<PptxCommandEnvironment['table']>) {
  return table.range ?? { firstRow: table.row, firstColumn: table.column, lastRow: table.row, lastColumn: table.column };
}

function styleFlags(options: Partial<PptxTableStyleFlags> | undefined, current: PptxTableStyleFlags | undefined): boolean {
  return Boolean(current && options) && Object.entries(options!).every(([key, flag]) => current![key as keyof PptxTableStyleFlags] === flag);
}

/**
 * @internal Gates of the table cell, table insertion and picture commands; other ids are left
 * to the built-in gate.
 */
export function pptxCellGates(id: PptxCommandId, args: unknown, env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  if (!CELL_COMMANDS.has(id)) return undefined;
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  const t = env.translate;
  const table = env.table ?? null;
  const range = table ? commandCellRange(table) : null;
  switch (id) {
    case 'insertTable': {
      const options: PptxCommandChoice<'insertTable'>[] = TABLE_SIZES.map((size) => ({
        args: size, label: t('toolbar.tableSize', { rows: size.rows, columns: size.columns }) }));
      return { gate: writeGate(env) ?? reviewGate(env) ?? slideGate(env), value: null, options } as PptxCommandEvaluation;
    }
    case 'tableCellFill': {
      const fill = table?.fill;
      return { gate: tableGate(env), value: fill && fill !== 'none' ? fill : null,
        ...(table ? { active: fill === null ? 'mixed' : fill !== 'none' } : {}) } as PptxCommandEvaluation;
    }
    case 'tableBorders': {
      const options: PptxCommandChoice<'tableBorders'>[] = BORDER_EDGES.map((entry) => ({ args: { edges: entry.edges }, label: t(entry.labelKey) }));
      return { gate: tableGate(env), value: null, options } as PptxCommandEvaluation;
    }
    case 'mergeCells': {
      const several = range !== null && (range.firstRow !== range.lastRow || range.firstColumn !== range.lastColumn) && !table?.merged;
      return { gate: tableGate(env) ?? (several ? null : 'cell-range-required'), value: null };
    }
    case 'splitCell':
      return { gate: tableGate(env) ?? (table?.merged ? null : 'merged-cell-required'), value: null };
    case 'tableDistribute': {
      const axis = (args as PptxCommandArgs['tableDistribute'] | undefined)?.axis;
      const lines = (which: 'rows' | 'columns') => !table ? 0 : table.cells && range
        ? which === 'rows' ? range.lastRow - range.firstRow + 1 : range.lastColumn - range.firstColumn + 1
        : (which === 'rows' ? table.rows : table.columns) ?? 0;
      const enough = axis ? lines(axis) >= 2 : lines('rows') >= 2 || lines('columns') >= 2;
      const options: PptxCommandChoice<'tableDistribute'>[] = [
        { args: { axis: 'rows' }, label: t('toolbar.distributeRows') },
        { args: { axis: 'columns' }, label: t('toolbar.distributeColumns') },
      ];
      return { gate: tableGate(env) ?? (enough ? null : 'cell-range-required'), value: null, options } as PptxCommandEvaluation;
    }
    case 'tableStyleOptions': {
      const current = table?.style;
      const options: PptxCommandChoice<'tableStyleOptions'>[] = TABLE_STYLE_FLAGS.map((entry) => ({
        args: { [entry.flag]: true }, label: t(entry.labelKey) }));
      return { gate: tableGate(env), value: current ?? null,
        ...(args !== undefined ? { active: styleFlags(args as Partial<PptxTableStyleFlags>, current) } : {}), options } as PptxCommandEvaluation;
    }
    case 'cropPicture':
      return { gate: pictureGate(env), value: env.shape?.picture?.crop ?? null } as PptxCommandEvaluation;
    case 'replaceImage':
      return { gate: pictureGate(env), value: null };
    case 'resetPicture': {
      const options: PptxCommandChoice<'resetPicture'>[] = [
        { args: { size: false }, label: t('toolbar.resetPicture') },
        { args: { size: true }, label: t('toolbar.resetPictureAndSize') },
      ];
      return { gate: pictureGate(env), value: null, options } as PptxCommandEvaluation;
    }
    case 'chartData': {
      const chart = env.shape?.chart ?? null;
      return { gate: writeGate(env) ?? reviewGate(env) ?? (!chart ? 'chart-required' : chart.refusal ? 'chart-not-editable' : null),
        value: chart ? { workbook: chart.workbook, refusal: chart.refusal } : null } as PptxCommandEvaluation;
    }
    default:
      return { gate: writeGate(env) ?? reviewGate(env) ?? (env.shape?.altText ? null : 'shape-required'),
        value: env.shape?.altText ?? null } as PptxCommandEvaluation;
  }
}
