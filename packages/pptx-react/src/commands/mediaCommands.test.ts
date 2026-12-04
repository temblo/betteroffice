import { describe, expect, test } from 'bun:test';
import { evaluatePptxCommand } from './evaluate';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';

const video = { kind: 'video' as const, contentType: 'video/mp4', asset: 'ppt/media/media1.mp4',
  options: { play: 'onClick' as const, loop: false, hideWhenStopped: false, volume: 1, muted: false, trimStartMs: 0, trimEndMs: 0 } };

describe('media commands', () => {
  test('insert media on the current slide and refuse files the editor does not add', () => {
    const bytes = new ArrayBuffer(16);
    expect(evaluatePptxCommand('insertMedia', { contentType: 'video/mp4', bytes }, testEnvironment()).enabled).toBe(true);
    expect(evaluatePptxCommand('insertMedia', { contentType: 'audio/ogg', bytes, options: { play: 'auto' } }, testEnvironment()).enabled)
      .toBe(true);
    for (const args of [
      { contentType: 'video/avi', bytes },
      { contentType: 'video/mp4', bytes: new ArrayBuffer(0) },
      { contentType: 'video/mp4', bytes, poster: { contentType: 'image/svg+xml', bytes } },
      { contentType: 'video/mp4', bytes, options: { volume: 3 } },
    ]) expect(evaluatePptxCommand('insertMedia', args as never, testEnvironment()).disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('insertMedia', { contentType: 'video/mp4', bytes }, testEnvironment({ slide: null })).disabledReason?.code)
      .toBe('slide-required');
    expect(PPTX_COMMAND_DESCRIPTORS.insertMedia.mutatesDocument).toBe(true);
  });

  test('playback options need a selected video or audio and report its playback', () => {
    const base = testEnvironment();
    const env = testEnvironment({ shape: { ...base.shape!, media: video } });
    expect(evaluatePptxCommand('mediaOptions', undefined, env)).toMatchObject({ enabled: true,
      value: { kind: 'video', play: 'onClick', loop: false, volume: 1 } });
    expect(evaluatePptxCommand('mediaOptions', { play: 'auto', loop: true }, env).enabled).toBe(true);
    expect(evaluatePptxCommand('mediaOptions', { play: 'never' } as never, env).disabledReason?.code).toBe('invalid-arguments');
    expect(evaluatePptxCommand('mediaOptions', { loop: true }, base).disabledReason).toMatchObject({ code: 'media-required',
      message: 'Select a video or audio first.' });
  });
});
