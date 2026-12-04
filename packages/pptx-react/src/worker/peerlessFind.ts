import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { PptxEditStep } from '@betteroffice/pptx';
import { invokePeerless } from './peerlessObjectCommands';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import type { PptxCommandArgs } from '../commands/types';

async function batch(run: PeerlessPresentation, steps: PptxEditStep[]): Promise<PresentationCommandAck> {
  const { version } = await run.client.flush();
  run.require();
  return run.store.dispatch({ kind: 'applyEdits', payload: { request: { expectVersion: version, source: 'host', steps },
    inputTime: performance.now(), undoGroup: 'batch' } });
}

/** @internal `text` with UTF-16 `start` to `end` replaced. */
export function spliceText(text: string, start: number, end: number, replacement: string): string {
  const units = [...text].flatMap((char) => char.length === 2 ? [char[0]!, char[1]!] : [char]);
  return [...units.slice(0, start), replacement, ...units.slice(end)].join('');
}

/** @internal Runs the replace commands; `null` when the match no longer names a slide. */
export async function peerlessFindCommand<K extends 'replaceText' | 'replaceAll'>(run: PeerlessPresentation, id: K,
  args: PptxCommandArgs[K]): Promise<PresentationCommandAck | null> {
  if (id === 'replaceAll') {
    const value = args as PptxCommandArgs['replaceAll'];
    return invokePeerless(run, { method: 'replaceAllText', args: [value.query, value.replacement] });
  }
  const { match, replacement } = args as PptxCommandArgs['replaceText'];
  if (!run.client.state.slides.some((slide) => slide.id === match.slideId)) return null;
  if (match.shapeId !== undefined && match.storyId !== undefined) {
    const target = { kind: 'range' as const, slideId: match.slideId, shapeId: match.shapeId, storyId: match.storyId,
      start: match.start, end: match.end };
    const expect = { text: match.text };
    return batch(run, [replacement ? { op: 'replaceText', target, text: replacement, expect }
      : { op: 'deleteText', target, expect }]);
  }
  const read = await run.client.read({ slideIds: [match.slideId] });
  run.require();
  if (!read.result.ok) return null;
  const notes = read.result.slides[0]?.notes ?? '';
  if (spliceText(notes, match.start, match.end, match.text) !== notes) return null;
  return batch(run, [{ op: 'setSlideNotes', target: { slideId: match.slideId },
    text: spliceText(notes, match.start, match.end, replacement),
    expect: { text: notes } }]);
}
