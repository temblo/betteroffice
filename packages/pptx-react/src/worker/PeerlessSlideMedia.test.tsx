import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, it, spyOn } from 'bun:test';
import type { MediaSnapshot, SlideDisplayList } from '@betteroffice/pptx';
import { PeerlessPresentationOverlay } from './PeerlessPresentationOverlay';
import { hiddenMediaShapes, mediaEnd, mediaStart, mediaTick, slideMediaSpots } from '../slideshow/media';
import { paintStates, slideTimeline } from '../slideshow/timeline';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => {
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

const options = { play: 'onClick', loop: false, hideWhenStopped: false, volume: 1, muted: false, trimStartMs: 0,
  trimEndMs: 0 } as const;

function media(overrides: Partial<MediaSnapshot['options']> = {}, kind: 'video' | 'audio' = 'video'): MediaSnapshot {
  return { kind, contentType: kind === 'video' ? 'video/mp4' : 'audio/mpeg', asset: `ppt/media/${kind}.bin`,
    options: { ...options, ...overrides } };
}

const slide = (entries: Record<string, MediaSnapshot>): SlideDisplayList => ({
  contractVersion: 1,
  width: 320,
  height: 180,
  primitives: Object.keys(entries).map((shapeId, index) => ({
    kind: 'image', name: shapeId, assetId: `poster-${index}`, objectId: index + 1, shapeId,
    x: 20 + index * 150, y: 30, w: 120, h: 90,
  })),
  media: entries,
} as SlideDisplayList);

it('finds where each media shape sits and which a slideshow leaves unpainted', () => {
  const list = slide({ clip: media(), sound: media({ hideWhenStopped: true }, 'audio') });
  expect(slideMediaSpots(list).map((spot) => [spot.shapeId, spot.rect])).toEqual([
    ['clip', { x: 20, y: 30, width: 120, height: 90 }],
    ['sound', { x: 170, y: 30, width: 120, height: 90 }],
  ]);
  expect(hiddenMediaShapes(list)).toEqual(['sound']);
  const states = paintStates(slideTimeline({}, () => []), list, 0, Infinity);
  expect(states.shapes.get('sound')).toEqual({ hidden: true });
  expect(states.shapes.has('clip')).toBe(false);
  expect(slideMediaSpots({ ...list, media: {} })).toEqual([]);
});

it('starts and stops trimmed media, and loops it from its trimmed start', () => {
  const trimmed = media({ trimStartMs: 1_500, trimEndMs: 500 });
  expect(mediaStart(trimmed)).toBe(1.5);
  expect(mediaEnd(trimmed, 10)).toBe(9.5);
  expect(mediaEnd(trimmed, Number.NaN)).toBe(Infinity);
  expect(mediaTick(trimmed, 5, 10)).toBe('play');
  expect(mediaTick(trimmed, 9.6, 10)).toBe('stop');
  expect(mediaTick({ ...trimmed, options: { ...trimmed.options, loop: true } }, 9.6, 10)).toBe('restart');
});

it('plays video on a click on it without advancing the slideshow, and autoplays with the slide', async () => {
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
    (() => new Proxy({}, { get: () => () => {} })) as unknown as typeof HTMLCanvasElement.prototype.getContext);
  const played: string[] = [];
  const play = spyOn(HTMLMediaElement.prototype, 'play').mockImplementation(function (this: HTMLMediaElement) {
    played.push(this.getAttribute('data-shape-id') ?? '');
    Object.defineProperty(this, 'paused', { configurable: true, value: false });
    this.dispatchEvent(new Event('play'));
    return Promise.resolve();
  });
  const pause = spyOn(HTMLMediaElement.prototype, 'pause').mockImplementation(function (this: HTMLMediaElement) {
    Object.defineProperty(this, 'paused', { configurable: true, value: true });
    this.dispatchEvent(new Event('pause'));
  });
  const sources: string[] = [];
  try {
    const view = render(
      <PeerlessPresentationOverlay
        frameSource={async () => ({ frame: slide({ clip: media(), music: media({ play: 'auto', loop: true, volume: 0.5 }, 'audio') }),
          resolveImage: () => null, release: () => {} })}
        mediaSource={async (asset) => { sources.push(asset); return `blob:${asset}`; }}
        slideCount={2}
        startIndex={0}
        label="Presentation"
        counterLabel={(current, total) => `${current} / ${total}`}
        exitLabel="Exit"
        previousLabel="Previous"
        nextLabel="Next"
        onExit={() => {}}
        onError={() => {}}
      />
    );
    await waitFor(() => expect(view.getAllByTestId('pptx-slideshow-media').length).toBe(2));
    await waitFor(() => expect(played).toEqual(['music']));
    const [video, audio] = view.getAllByTestId('pptx-slideshow-media') as HTMLMediaElement[];
    expect(video!.tagName).toBe('VIDEO');
    expect(audio!.tagName).toBe('AUDIO');
    expect(audio!.volume).toBe(0.5);
    expect(video!.style.visibility).toBe('hidden');
    expect(sources.sort()).toEqual(['ppt/media/audio.bin', 'ppt/media/video.bin']);
    const toggle = view.getAllByTestId('pptx-slideshow-media-toggle').find((button) => button.getAttribute('data-shape-id') === 'clip')!;
    await act(async () => { fireEvent.click(toggle); });
    expect(played).toEqual(['music', 'clip']);
    expect(video!.style.visibility).toBe('visible');
    expect(view.getByText('1 / 2')).toBeTruthy();
    await act(async () => { fireEvent.click(toggle); });
    expect(pause).toHaveBeenCalled();
    view.unmount();
  } finally {
    context.mockRestore();
    play.mockRestore();
    pause.mockRestore();
  }
});
