import { expect, test } from 'bun:test';
import { act, waitFor } from '@testing-library/react';
import { open } from './peerlessTestHarness';

function mp4(size = 2048): Uint8Array {
  const bytes = new Uint8Array(size).fill(3);
  bytes.set([0, 0, 0, 0x18, ...new TextEncoder().encode('ftypisom')]);
  return bytes;
}

test('the host inserts video, reads its bytes and playback, and sets options; the stage badges it', async () => {
  const value = await open();
  const bytes = mp4();
  let shapeId = '';
  await act(async () => {
    shapeId = await value.api.insertMedia({ bytes, contentType: 'video/mp4', name: 'Clip', options: { loop: true } });
  });
  const access = await value.api.handleAsync();
  const slide = (await access.snapshot()).slides[0]!;
  const shape = slide.shapes.find((entry) => entry.id === shapeId)!;
  expect(shape.name).toBe('Clip');
  expect(shape.media).toMatchObject({ kind: 'video', options: { loop: true, play: 'onClick' } });
  const file = await value.api.mediaFile(slide.id, shapeId);
  expect(file.media.kind).toBe('video');
  expect([...file.bytes]).toEqual([...bytes]);
  await act(async () => { await value.api.setMediaOptions(slide.id, shapeId, { play: 'auto', hideWhenStopped: true }); });
  expect((await value.api.mediaFile(slide.id, shapeId)).media.options).toMatchObject({ play: 'auto', hideWhenStopped: true });
  await waitFor(() => expect(value.view.getAllByTestId('pptx-media-badge').map((badge) => badge.getAttribute('data-kind')))
    .toEqual(['video']));
  await act(async () => { await value.api.selectShapes(slide.id, [shapeId]); });
  expect(value.api.commands.getState('mediaOptions', undefined).value).toMatchObject({ kind: 'video', play: 'auto' });
  await act(async () => { expect(await value.api.commands.execute('mediaOptions', { volume: 0.25 })).toMatchObject({ ok: true }); });
  expect((await value.api.mediaFile(slide.id, shapeId)).media.options.volume).toBe(0.25);
  await expect(value.api.insertMedia({ bytes, contentType: 'video/avi' })).rejects.toMatchObject({ code: 'invalid-arguments' });
  await expect(value.api.mediaFile(slide.id, slide.shapes[0]!.id)).rejects.toMatchObject({ code: 'invalid-arguments' });
  const saved = await value.api.save();
  expect(saved.byteLength).toBeGreaterThan(bytes.length);
});
