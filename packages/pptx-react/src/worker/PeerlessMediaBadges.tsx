import { useSyncExternalStore } from 'react';
import { slideMediaSpots } from '../slideshow/media';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const BADGE = 28;

/** @internal A play or sound badge at the bottom left of each video and audio poster on the stage. */
export function PeerlessMediaBadges({ run }: { run: PeerlessPresentation }) {
  const visual = useSyncExternalStore(run.subscribeVisual, run.getVisualSnapshot, run.getVisualSnapshot);
  const frame = visual?.view.confirmed;
  if (!visual || !frame?.displayList.media) return null;
  const spots = slideMediaSpots(frame.displayList);
  if (!spots.length) return null;
  const scale = visual.fit.scale;
  return <div aria-hidden data-testid="pptx-media-badges"
    style={{ position: 'absolute', left: 0, top: 0, width: 0, height: 0, zIndex: 3, pointerEvents: 'none' }}>
    {spots.map((spot) => {
      const size = Math.min(BADGE, Math.max(16, Math.min(spot.rect.width, spot.rect.height) * scale / 3));
      return <svg key={spot.shapeId} data-testid="pptx-media-badge" data-shape-id={spot.shapeId} data-kind={spot.media.kind}
        width={size} height={size} viewBox="0 0 24 24"
        style={{ position: 'absolute', left: spot.rect.x * scale + 6, top: (spot.rect.y + spot.rect.height) * scale - size - 6 }}>
        <circle cx="12" cy="12" r="11" fill="rgba(17, 20, 24, 0.72)" stroke="rgba(255, 255, 255, 0.9)" strokeWidth="1" />
        {spot.media.kind === 'video'
          ? <path d="M10 7.5 L16.5 12 L10 16.5 Z" fill="#fff" />
          : <path d="M7 10 H9.5 L13 7 V17 L9.5 14 H7 Z M15 9.5 Q17 12 15 14.5" fill="#fff" stroke="#fff" strokeWidth="1.2" strokeLinejoin="round" />}
      </svg>;
    })}
  </div>;
}
