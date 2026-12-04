import { describe, expect, test } from 'bun:test';
import { cellFormatSteps } from './peerlessCellCommands';
import { formattingPatch } from './peerlessTextCommands';
import type { PeerlessTableCells } from './peerlessTableCells';

const box = { x: 0, y: 0, w: 10, h: 10 };
const table: PeerlessTableCells = {
  shapeId: 'table', rows: 2, columns: 3,
  cells: [
    { row: 0, column: 0, rowSpan: 1, columnSpan: 2, storyId: 'a', ...box },
    { row: 0, column: 2, rowSpan: 1, columnSpan: 1, storyId: 'b', ...box },
    { row: 1, column: 0, rowSpan: 1, columnSpan: 1, storyId: 'c', ...box },
    { row: 1, column: 1, rowSpan: 1, columnSpan: 1, storyId: 'd', ...box },
    { row: 1, column: 2, rowSpan: 1, columnSpan: 1, storyId: 'e', ...box },
  ],
};
const stories = [
  { storyId: 'a', text: 'Merged' }, { storyId: 'b', text: 'Right' }, { storyId: 'c', text: '' },
  { storyId: 'd', text: 'Two\nlines' }, { storyId: 'e', text: 'Outside' },
];

describe('formatting selected table cells', () => {
  test('formats the whole text of every selected cell that has text, as one batch', () => {
    const steps = cellFormatSteps('slide', table, { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, stories,
      { bold: true });
    expect(steps).toEqual([
      { op: 'formatText', patch: { bold: true },
        target: { kind: 'range', slideId: 'slide', shapeId: 'table', storyId: 'a', start: 0, end: 6 } },
      { op: 'formatText', patch: { bold: true },
        target: { kind: 'range', slideId: 'slide', shapeId: 'table', storyId: 'd', start: 0, end: 9 } },
    ]);
    expect(cellFormatSteps('slide', table, { firstRow: 1, firstColumn: 0, lastRow: 1, lastColumn: 0 }, stories,
      { bold: true })).toEqual([]);
  });

  test('toggles read the caret cell and steps take the next listed size', () => {
    const formatting = { bold: true, italic: false, underline: 'none', strike: 'noStrike', fontSizePt: 14 };
    expect(formattingPatch(formatting as never, 'bold', 18)).toEqual({ bold: false });
    expect(formattingPatch(formatting as never, 'underline', 18)).toEqual({ underline: 'sng' });
    expect(formattingPatch(formatting as never, { type: 'textColor', value: '#FF0000' }, 18)).toEqual({ color: '#FF0000' });
    expect(formattingPatch(formatting as never, { type: 'fontSizeStep', direction: 'increase', sizes: [12, 14, 18] }, 18))
      .toEqual({ fontSizePt: 18 });
    expect(formattingPatch(null, { type: 'fontSizeStep', direction: 'decrease', sizes: [12, 14, 18] }, 18))
      .toEqual({ fontSizePt: 14 });
    expect(formattingPatch(formatting as never, { type: 'align', value: 'center' } as never, 18)).toBeNull();
  });
});
