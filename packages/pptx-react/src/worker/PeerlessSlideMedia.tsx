import { useEffect, useRef, useState, type PointerEvent, type SyntheticEvent } from 'react';
import { mediaStart, mediaTick, type SlideMediaSpot } from '../slideshow/media';
import { useTranslation } from '../i18n';

/** Where a slideshow reads a media file: an address a media element plays, or `null` without one. */
export type SlideMediaSource = (asset: string, contentType: string | undefined) => Promise<string | null>;

function stop(event: SyntheticEvent) {
  event.stopPropagation();
}

/**
 * @internal Plays a slide's video and audio over its painted posters: with the slide or on a click
 * on the shape, looping, trimmed and at their volume; a video shows while it plays or is paused
 * part way, and the poster shows again when it ends. Everything stops when the slide changes.
 */
export function PeerlessSlideMedia({ spots, scale, source }: {
  spots: readonly SlideMediaSpot[];
  scale: number;
  source: SlideMediaSource;
}) {
  const { t } = useTranslation();
  const playLabel = t('presentation.playMedia');
  const pauseLabel = t('presentation.pauseMedia');
  return <>{spots.map((spot) => <MediaPlayer key={spot.shapeId} spot={spot} scale={scale} source={source}
    playLabel={playLabel} pauseLabel={pauseLabel} />)}</>;
}

function MediaPlayer({ spot, scale, source, playLabel, pauseLabel }: {
  spot: SlideMediaSpot;
  scale: number;
  source: SlideMediaSource;
  playLabel: string;
  pauseLabel: string;
}) {
  const element = useRef<HTMLVideoElement & HTMLAudioElement>(null);
  const [url, setUrl] = useState<string | null>(null);
  const [state, setState] = useState<'idle' | 'playing' | 'paused'>('idle');
  const { media } = spot;
  useEffect(() => {
    let live = true;
    if (!media.asset) return;
    void source(media.asset, media.contentType).then((address) => { if (live) setUrl(address); }, () => {});
    return () => { live = false; };
  }, [media.asset, media.contentType, source]);
  useEffect(() => {
    const player = element.current;
    if (!player || !url) return;
    player.volume = Math.min(1, Math.max(0, media.options.volume));
    player.muted = media.options.muted;
    if (media.options.play === 'auto') {
      player.currentTime = mediaStart(media);
      void player.play().catch(() => setState('idle'));
    }
    return () => { player.pause(); };
  }, [url, media]);
  const toggle = () => {
    const player = element.current;
    if (!player || !url) return;
    if (player.paused) {
      if (state === 'idle') player.currentTime = mediaStart(media);
      void player.play().catch(() => setState('idle'));
    } else {
      player.pause();
    }
  };
  const onTime = () => {
    const player = element.current;
    if (!player) return;
    const next = mediaTick(media, player.currentTime, player.duration);
    if (next === 'restart') player.currentTime = mediaStart(media);
    else if (next === 'stop') {
      player.pause();
      setState('idle');
    }
  };
  const box = { position: 'absolute' as const, left: spot.rect.x * scale, top: spot.rect.y * scale,
    width: spot.rect.width * scale, height: spot.rect.height * scale };
  const clickable = media.kind === 'video' || !media.options.hideWhenStopped;
  const events = {
    onPlay: () => setState('playing'),
    onPause: () => setState((current) => current === 'idle' ? 'idle' : 'paused'),
    onEnded: () => setState('idle'),
    onTimeUpdate: onTime,
    loop: false,
    preload: 'auto' as const,
    ...(url ? { src: url } : {}),
  };
  const press = (event: PointerEvent) => {
    event.stopPropagation();
  };
  return <>
    {media.kind === 'video'
      ? <video ref={element} {...events} playsInline data-testid="pptx-slideshow-media" data-shape-id={spot.shapeId}
        style={{ ...box, objectFit: 'contain', pointerEvents: 'none', visibility: state === 'idle' ? 'hidden' : 'visible' }} />
      : <audio ref={element} {...events} data-testid="pptx-slideshow-media" data-shape-id={spot.shapeId} />}
    {clickable && <button type="button" data-testid="pptx-slideshow-media-toggle" data-shape-id={spot.shapeId}
      aria-label={state === 'playing' ? pauseLabel : playLabel} aria-pressed={state === 'playing'} tabIndex={-1}
      onPointerDown={press} onPointerUp={press} onClick={(event) => { stop(event); toggle(); }}
      style={{ ...box, background: 'transparent', border: 0, padding: 0, cursor: 'pointer' }} />}
  </>;
}
