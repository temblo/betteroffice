import { indexHitGeometry, transformedRect } from '@betteroffice/pptx/worker';
import type { MediaSnapshot, SlideDisplayList } from '@betteroffice/pptx';

/** A media shape of a painted slide: where it sits, in display list pixels, and how it plays. */
export interface SlideMediaSpot {
  shapeId: string;
  media: MediaSnapshot;
  rect: { x: number; y: number; width: number; height: number };
}

/** The media shapes a slide's display list paints, with the box each one's poster covers. */
export function slideMediaSpots(list: SlideDisplayList): SlideMediaSpot[] {
  const media = list.media;
  if (!media || !Object.keys(media).length) return [];
  const geometry = indexHitGeometry(list);
  const spots: SlideMediaSpot[] = [];
  for (const [shapeId, entry] of Object.entries(media)) {
    const rects = geometry.hits.filter((hit) => hit.primitive.shapeId === shapeId).map((hit) => transformedRect(hit.transforms,
      { x: hit.primitive.x, y: hit.primitive.y, width: hit.primitive.w, height: hit.primitive.h }));
    if (!rects.length) continue;
    const x = Math.min(...rects.map((rect) => rect.x));
    const y = Math.min(...rects.map((rect) => rect.y));
    spots.push({ shapeId, media: entry, rect: { x, y, width: Math.max(...rects.map((rect) => rect.x + rect.width)) - x,
      height: Math.max(...rects.map((rect) => rect.y + rect.height)) - y } });
  }
  return spots;
}

/** The shapes a slideshow leaves unpainted: media hidden while it does not play. */
export function hiddenMediaShapes(list: SlideDisplayList): string[] {
  return Object.entries(list.media ?? {}).filter(([, media]) => media.options.hideWhenStopped).map(([shapeId]) => shapeId);
}

/** Seconds a trimmed media file starts at. */
export function mediaStart(media: MediaSnapshot): number {
  return Math.max(0, media.options.trimStartMs) / 1000;
}

/** Seconds a trimmed media file of `duration` seconds stops at; `Infinity` while the duration is unknown. */
export function mediaEnd(media: MediaSnapshot, duration: number): number {
  if (!Number.isFinite(duration) || duration <= 0) return Infinity;
  return Math.max(mediaStart(media), duration - Math.max(0, media.options.trimEndMs) / 1000);
}

/**
 * What a player does at `time` seconds of a file `duration` seconds long: keep playing, go back
 * to the trimmed start of a looping file, or stop at the trimmed end.
 */
export function mediaTick(media: MediaSnapshot, time: number, duration: number): 'play' | 'restart' | 'stop' {
  if (time < mediaEnd(media, duration)) return 'play';
  return media.options.loop ? 'restart' : 'stop';
}
