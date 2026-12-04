import type { PptxEditStep, PptxStoryText, TextStylePatch } from '@betteroffice/pptx';
import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import { commandCellRange } from '../commands/cellGates';
import { peerlessTableCells, type PeerlessCellRange, type PeerlessTableCells } from './peerlessTableCells';
import type { PptxCommandEnvironment } from '../commands/evaluate';
import type { PptxCommandArgs } from '../commands/types';
import { invokePeerless } from './peerlessObjectCommands';
import type { PeerlessPresentation } from './usePeerlessPresentation';

type TableCommand = 'tableCellFill' | 'tableBorders' | 'mergeCells' | 'splitCell' | 'tableDistribute' | 'tableStyleOptions';
type PictureCommand = 'cropPicture' | 'replaceImage' | 'resetPicture' | 'altText' | 'chartData';

/** One table operation over the selected cells, or the caret's cell. */
export function peerlessTableCommand<K extends TableCommand>(run: PeerlessPresentation, env: PptxCommandEnvironment, id: K,
  args: PptxCommandArgs[K]): Promise<PresentationCommandAck> | null {
  const table = env.table;
  const slideId = env.slide?.id;
  if (!table || !slideId) return null;
  const range = commandCellRange(table);
  const shape = table.shapeId;
  switch (id) {
    case 'tableCellFill':
      return invokePeerless(run, { method: 'setTableCellFill', args: [slideId, shape, range, (args as PptxCommandArgs['tableCellFill']).color] });
    case 'tableBorders': {
      const { edges, color, widthPt } = args as PptxCommandArgs['tableBorders'];
      return invokePeerless(run, { method: 'setTableCellBorders', args: [slideId, shape, range,
        { edges, ...(color !== undefined ? { color } : {}), ...(widthPt !== undefined ? { widthPt } : {}) }] });
    }
    case 'mergeCells':
      return invokePeerless(run, { method: 'mergeTableCells', args: [slideId, shape, range] });
    case 'splitCell':
      return invokePeerless(run, { method: 'splitTableCell', args: [slideId, shape, table.row, table.column] });
    case 'tableDistribute': {
      const { axis } = args as PptxCommandArgs['tableDistribute'];
      return invokePeerless(run, { method: 'distributeTable', args: table.cells ? [slideId, shape, axis, range] : [slideId, shape, axis] });
    }
    default:
      return invokePeerless(run, { method: 'setTableStyleOptions', args: [slideId, shape, args as PptxCommandArgs['tableStyleOptions']] });
  }
}

/** Base64 of `bytes`, in slices small enough for `String.fromCharCode`. */
export function bytesToBase64(bytes: ArrayBuffer): string {
  const data = new Uint8Array(bytes);
  let binary = '';
  for (let offset = 0; offset < data.length; offset += 8192) binary += String.fromCharCode(...data.subarray(offset, offset + 8192));
  return btoa(binary);
}

/** One picture or alternative-text operation on the selected shape. */
export function peerlessPictureCommand<K extends PictureCommand>(run: PeerlessPresentation, id: K,
  args: PptxCommandArgs[K]): Promise<PresentationCommandAck> | null {
  const selected = run.store.getSnapshot().selection;
  if (selected?.kind !== 'object') return null;
  const { slideId, shapeId } = selected;
  switch (id) {
    case 'cropPicture':
      return invokePeerless(run, { method: 'setPictureCrop', args: [slideId, shapeId, (args as NonNullable<PptxCommandArgs['cropPicture']>).crop] });
    case 'replaceImage': {
      const { contentType, bytes } = args as NonNullable<PptxCommandArgs['replaceImage']>;
      return invokePeerless(run, { method: 'replacePicture', args: [slideId, shapeId,
        { contentType: contentType === 'image/jpg' ? 'image/jpeg' : contentType, mediaBase64: bytesToBase64(bytes) }] });
    }
    case 'resetPicture':
      return invokePeerless(run, { method: 'resetPicture', args: [slideId, shapeId, (args as PptxCommandArgs['resetPicture']).size] });
    case 'chartData':
      return invokePeerless(run, { method: 'setChartData', args: [slideId, shapeId, (args as PptxCommandArgs['chartData']).table] });
    default:
      return invokePeerless(run, { method: 'setShapeAltText', args: [slideId, shapeId, args as PptxCommandArgs['altText']] });
  }
}

/** A `formatText` step over the whole text of each cell of `range` that has text. */
export function cellFormatSteps(slideId: string, table: PeerlessTableCells, range: PeerlessCellRange,
  stories: readonly Pick<PptxStoryText, 'storyId' | 'text'>[], patch: TextStylePatch): PptxEditStep[] {
  const lengths = new Map(stories.map((story) => [story.storyId, story.text.length]));
  return table.cells.flatMap((cell): PptxEditStep[] => {
    const end = cell.storyId ? lengths.get(cell.storyId) ?? 0 : 0;
    const inside = cell.row >= range.firstRow && cell.row <= range.lastRow &&
      cell.column >= range.firstColumn && cell.column <= range.lastColumn;
    return inside && end > 0 && cell.storyId ? [{ op: 'formatText', patch,
      target: { kind: 'range', slideId, shapeId: table.shapeId, storyId: cell.storyId, start: 0, end } }] : [];
  });
}

/** Formats the text of every selected table cell as one change; `null` without selected cells. */
export async function peerlessCellFormat(run: PeerlessPresentation, env: PptxCommandEnvironment,
  patch: TextStylePatch): Promise<PresentationCommandAck | null> {
  const table = env.table;
  const slideId = env.slide?.id;
  if (!table?.cells || !slideId) return null;
  await run.store.fence();
  run.require();
  const primitives = run.store.getSnapshot().confirmed?.displayList.primitives;
  const cells = primitives ? peerlessTableCells(primitives, table.shapeId) : null;
  if (!cells) return null;
  const { result } = await run.client.read({ slideIds: [slideId] });
  run.require();
  if (!result.ok) return null;
  const steps = cellFormatSteps(slideId, cells, commandCellRange(table), result.stories, patch);
  if (!steps.length) return null;
  return run.store.dispatch({ kind: 'applyEdits', payload: { request: { expectVersion: result.version, steps },
    inputTime: performance.now(), undoGroup: 'format' } });
}
