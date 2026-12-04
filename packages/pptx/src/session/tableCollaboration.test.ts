import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { CollaborationProvider } from '../collaboration/provider';
import type { CollaborationTransport } from '../collaboration/types';
import { initWasm, openPresentation, type PresentationHandle } from '../wasm/loader';
import { createPresentationCollaboration } from './collaboration';

let source: Uint8Array;
beforeAll(async () => {
  await initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/table-basic.pptx', import.meta.url)));
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(/ (gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, ''));
  source = await zip.generateAsync({ type: 'uint8array' });
});

function table(handle: PresentationHandle): [string, string] {
  const slide = handle.snapshot().slides[0]!;
  const shape = slide.shapes.find((shape) => (shape.graphic as { type?: string } | null)?.type === 'table')!;
  return [slide.id, shape.id];
}

const edits: Array<(handle: PresentationHandle) => unknown> = [
  (handle) => handle.insertTableRow(...table(handle), 0, 'after', ['New']),
  (handle) => handle.insertTableColumn(...table(handle), 0, 'before'),
  (handle) => handle.deleteTableRow(...table(handle), 0),
  (handle) => handle.deleteTableColumn(...table(handle), 0),
];

const idle: CollaborationTransport = {
  connect() {},
  disconnect() {},
  send() { return true; },
  onEvent() { return () => {}; },
};

test('table structure edits work alone and while the deck is collaborative, and merge between replicas', () => {
  const solo = openPresentation(source);
  const shared = openPresentation(source);
  const peer = openPresentation(source);
  const pipe = createPresentationCollaboration(shared);
  try {
    const original = solo.snapshot();
    for (const edit of edits) {
      expect(() => edit(solo)).not.toThrow();
      solo.addUndoBoundary();
    }
    const edited = solo.snapshot();
    for (let step = 0; step < 8 && solo.undo().applied; step++);
    expect(solo.snapshot()).toEqual(original);
    for (let step = 0; step < 8 && solo.redo().applied; step++);
    expect(solo.snapshot()).toEqual(edited);
    expect(shared.isCollaborative()).toBe(true);
    const [slide, shape] = table(shared);
    shared.insertTableRow(slide, shape, 0, 'after', ['Shared']);
    peer.insertTableRow(slide, shape, 0, 'after', ['Peer']);
    const fromShared = shared.encodeStateAsUpdate();
    const fromPeer = peer.encodeStateAsUpdate();
    shared.applyUpdate(fromPeer);
    peer.applyUpdate(fromShared);
    expect(shared.snapshot()).toEqual(peer.snapshot());
    const texts = shared.snapshot().slides[0]!.shapes.find((candidate) => candidate.id === shape)!.textStories
      .map((story) => story.paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join('\n'));
    expect(texts).toContain('Shared');
    expect(texts).toContain('Peer');
    expect(shared.canUndo()).toBe(true);
  } finally { pipe.dispose(); peer.dispose(); shared.dispose(); solo.dispose(); }
});

test('a provider marks its replica collaborative and keeps local table structure undo', () => {
  const handle = openPresentation(source);
  try {
    handle.insertTableRow(...table(handle), 0, 'after');
    expect(handle.canUndo()).toBe(true);
    const provider = new CollaborationProvider(handle, idle);
    try {
      expect(handle.canUndo()).toBe(true);
      expect(() => edits[0]!(handle)).not.toThrow();
      expect(handle.isCollaborative()).toBe(true);
    } finally { provider.destroy(); }
  } finally { handle.dispose(); }
});
