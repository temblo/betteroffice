import { describe, expect, test } from 'bun:test';
import type { PresentationCommandTableState } from '@betteroffice/pptx/worker';
import { evaluatePptxCommand } from './evaluate';
import { BORDER_EDGES, TABLE_SIZES, TABLE_STYLE_FLAGS } from './cellGates';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';
import { draggedCrop } from '../worker/PeerlessCropOverlay';

const style = { firstRow: true, lastRow: false, firstCol: false, lastCol: false, bandRow: true, bandCol: false };

function table(overrides: Partial<PresentationCommandTableState> = {}): PresentationCommandTableState {
  return { shapeId: 'table', row: 0, column: 0, rows: 3, columns: 3,
    range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, cells: true, fill: '#12AB34', merged: false, style,
    ...overrides };
}

function state<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K] | undefined, cells: PresentationCommandTableState | null = table()) {
  return evaluatePptxCommand(id, args, testEnvironment({ table: cells }));
}

const picture = { crop: { left: 0.1, top: 0, right: 0.2, bottom: 0 } };
const altText = { title: 'Logo', description: 'The logo', decorative: false };

function pictureState<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K] | undefined, selected = true) {
  const base = testEnvironment();
  return evaluatePptxCommand(id, args, testEnvironment({
    shape: selected ? { ...base.shape!, formattable: false, picture, altText } : { ...base.shape!, picture: null, altText },
  }));
}

describe('table cell commands', () => {
  test('need a writable table cell and are document edits', () => {
    for (const [id, args] of [['tableCellFill', { color: '#FFFFFF' }], ['tableBorders', { edges: 'all' }], ['mergeCells', null],
      ['splitCell', null], ['tableDistribute', { axis: 'rows' }], ['tableStyleOptions', { firstRow: true }]] as const) {
      expect(state(id, args as never, null).disabledReason?.code).toBe('table-required');
      expect(evaluatePptxCommand(id, args as never, testEnvironment({ readOnly: true, table: table() })).disabledReason?.code).toBe('read-only');
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument).toBe(true);
    }
    expect(state('tableCellFill', undefined, null).disabledReason?.message).toBe('Place the cursor in a table cell first.');
  });

  test('cell fill reports the cells fill, mixed when they differ', () => {
    expect(state('tableCellFill', undefined)).toMatchObject({ enabled: true, value: '#12AB34', active: true });
    expect(state('tableCellFill', undefined, table({ fill: null }))).toMatchObject({ value: null, active: 'mixed' });
    expect(state('tableCellFill', undefined, table({ fill: 'none' }))).toMatchObject({ value: null, active: false });
    expect(state('tableCellFill', { color: 'red' }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('borders offer every edge choice and check color and width', () => {
    expect(state('tableBorders', undefined).options?.map((option) => option.args.edges)).toEqual(BORDER_EDGES.map((entry) => entry.edges));
    expect(state('tableBorders', undefined).options?.[1]?.label).toBe('Outside borders');
    expect(state('tableBorders', { edges: 'outside', color: '#000000', widthPt: 3 }).enabled).toBe(true);
    expect(state('tableBorders', { edges: 'outside', widthPt: 2000 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('tableBorders', { edges: 'diagonal' as never }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('merge needs several cells and split a merged one', () => {
    expect(state('mergeCells', null).enabled).toBe(true);
    const single = table({ cells: undefined, range: { firstRow: 1, firstColumn: 1, lastRow: 1, lastColumn: 1 } });
    expect(state('mergeCells', null, single).disabledReason?.code).toBe('cell-range-required');
    expect(state('mergeCells', null, single).disabledReason?.message).toBe('Select several cells first.');
    expect(state('mergeCells', null, table({ merged: true })).disabledReason?.code).toBe('cell-range-required');
    expect(state('splitCell', null).disabledReason?.code).toBe('merged-cell-required');
    expect(state('splitCell', null, table({ merged: true })).enabled).toBe(true);
  });

  test('distribute needs two rows or columns, of the selection or the table', () => {
    expect(state('tableDistribute', { axis: 'rows' }).enabled).toBe(true);
    expect(state('tableDistribute', undefined).options?.map((option) => option.args.axis)).toEqual(['rows', 'columns']);
    const row = table({ range: { firstRow: 1, firstColumn: 0, lastRow: 1, lastColumn: 2 } });
    expect(state('tableDistribute', { axis: 'rows' }, row).disabledReason?.code).toBe('cell-range-required');
    expect(state('tableDistribute', { axis: 'columns' }, row).enabled).toBe(true);
    expect(state('tableDistribute', { axis: 'rows' }, table({ cells: undefined })).enabled).toBe(true);
    expect(state('tableDistribute', { axis: 'rows' }, table({ cells: undefined, rows: 1 })).disabledReason?.code).toBe('cell-range-required');
  });

  test('style options report the flags and offer each one', () => {
    expect(state('tableStyleOptions', undefined)).toMatchObject({ enabled: true, value: style });
    expect(state('tableStyleOptions', undefined).options?.map((option) => Object.keys(option.args)[0]))
      .toEqual(TABLE_STYLE_FLAGS.map((entry) => entry.flag));
    expect(state('tableStyleOptions', undefined).options?.[0]).toMatchObject({ label: 'Header row', state: { active: true } });
    expect(state('tableStyleOptions', { bandCol: true }).active).toBe(false);
    expect(state('tableStyleOptions', {} as never).disabledReason?.code).toBe('invalid-arguments');
  });

  test('insert table offers sizes and needs a slide', () => {
    expect(state('insertTable', undefined).options?.map((option) => option.args)).toEqual([...TABLE_SIZES]);
    expect(state('insertTable', undefined).options?.[1]?.label).toBe('3 × 3 table');
    expect(state('insertTable', { rows: 2, columns: 76 }).disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('insertTable', { rows: 2, columns: 2 }, testEnvironment({ slide: null })).disabledReason?.code).toBe('slide-required');
    expect(state('insertTable', { rows: 2, columns: 2 }, null).enabled).toBe(true);
  });
});

describe('picture commands', () => {
  test('need one selected picture', () => {
    for (const [id, args] of [['cropPicture', null], ['replaceImage', null], ['resetPicture', { size: true }]] as const) {
      expect(pictureState(id, args as never)).toMatchObject({ enabled: true });
      expect(pictureState(id, args as never, false).disabledReason?.code).toBe('picture-required');
      expect(pictureState(id, args as never, false).disabledReason?.message).toBe('Select a picture first.');
    }
    expect(pictureState('cropPicture', undefined).value).toEqual(picture.crop);
    expect(pictureState('cropPicture', { crop: { left: 0.6, top: 0, right: 0.6, bottom: 0 } }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(pictureState('replaceImage', { contentType: 'image/png', bytes: new ArrayBuffer(0) }).disabledReason?.code)
      .toBe('invalid-arguments');
    expect(pictureState('resetPicture', undefined).options?.map((option) => option.label)).toEqual(['Reset picture', 'Reset picture and size']);
  });

  test('alt text reports and takes the selected shape text', () => {
    expect(pictureState('altText', undefined)).toMatchObject({ enabled: true, value: altText });
    expect(pictureState('altText', { description: 'New', decorative: true }).enabled).toBe(true);
    expect(pictureState('altText', { title: 7 } as never).disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('altText', { title: 'x' }, testEnvironment({ shape: null })).disabledReason?.code).toBe('shape-required');
  });

  test('chart data needs one selected chart whose data can be edited', () => {
    const base = testEnvironment();
    const chart = (value: { workbook: 'embedded' | 'linked' | 'none'; refusal: 'noWorkbook' | null } | null) =>
      testEnvironment({ shape: { ...base.shape!, chart: value } });
    const table = { categories: ['Q1'], series: [{ name: 'North', values: [1], source: 0 }] };
    expect(evaluatePptxCommand('chartData', undefined, chart({ workbook: 'embedded', refusal: null })))
      .toMatchObject({ enabled: true, value: { workbook: 'embedded', refusal: null } });
    expect(evaluatePptxCommand('chartData', { table }, chart({ workbook: 'linked', refusal: null })).enabled).toBe(true);
    expect(evaluatePptxCommand('chartData', { table }, chart({ workbook: 'none', refusal: 'noWorkbook' })).disabledReason)
      .toMatchObject({ code: 'chart-not-editable', message: "This chart's data can't be edited here." });
    expect(evaluatePptxCommand('chartData', { table }, chart(null)).disabledReason)
      .toMatchObject({ code: 'chart-required', message: 'Select a chart first.' });
    expect(evaluatePptxCommand('chartData', { table: 'rows' } as never, chart({ workbook: 'embedded', refusal: null }))
      .disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('chartData', { table }, testEnvironment({ readOnly: true, shape: { ...base.shape!,
      chart: { workbook: 'embedded', refusal: null } } })).disabledReason?.code).toBe('read-only');
    expect(PPTX_COMMAND_DESCRIPTORS.chartData.mutatesDocument).toBe(true);
  });

  test('crop handles move their edges and keep part of the image', () => {
    const whole = { left: 0, top: 0, right: 0, bottom: 0 };
    expect(draggedCrop(whole, 'w', 0.25, 0)).toEqual({ left: 0.25, top: 0, right: 0, bottom: 0 });
    expect(draggedCrop(whole, 'se', -0.1, -0.2)).toEqual({ left: 0, top: 0, right: 0.1, bottom: 0.2 });
    expect(draggedCrop(whole, 'nw', -0.5, -0.5)).toEqual(whole);
    expect(draggedCrop({ ...whole, right: 0.5 }, 'w', 0.9, 0)).toEqual({ left: 0.49, top: 0, right: 0.5, bottom: 0 });
  });
});
