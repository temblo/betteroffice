import type { CanvasImageResolver, PaintFontCoverage, SlideDisplayList, TextLinkTarget } from '@betteroffice/pptx';
import { useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type MouseEvent } from 'react';
import { sanitizeHref } from '../../../../shared/safeHref';
import { PresentationShell, type PresentationShellProps } from '../components/PresentationShell';
import { createSlideshowSession, type SlideshowSession } from '../slideshow/session';
import { slideLinkOptions } from './slideMirror';
import { slideLinkHotspots, type SlideLinkHotspot } from './slideLinkHotspots';
import { slideMediaSpots, type SlideMediaSpot } from '../slideshow/media';
import { PeerlessSlideMedia, type SlideMediaSource } from './PeerlessSlideMedia';

type FrameSource = (index: number) => Promise<{ frame: SlideDisplayList; resolveImage: CanvasImageResolver; release(): void }>;

export function PeerlessPresentationOverlay({
  frameSource,
  fontCoverage,
  subscribeRevision = idle,
  revision = none,
  slideIndex = noSlide,
  session: shared,
  onError,
  mediaSource,
  playLabel = 'Play',
  pauseLabel = 'Pause',
  ...shell
}: PresentationShellProps & {
  frameSource: FrameSource;
  fontCoverage?: PaintFontCoverage;
  subscribeRevision?: (listener: () => void) => () => void;
  revision?: (index: number) => string | null;
  /** The deck position of a slide id, for links an edit made. */
  slideIndex?: (slideId: string) => number | null;
  /** The editor's slideshow, which plays transitions and effects; one without them over `frameSource` when absent. */
  session?: SlideshowSession;
  onError: (error: unknown) => void;
  /** Where the slides' video and audio play from; without it they show their posters only. */
  mediaSource?: SlideMediaSource;
  playLabel?: string;
  pauseLabel?: string;
}) {
  const latest = useRef({ frameSource, slideCount: shell.slideCount, revision, onError, onExit: shell.onExit });
  latest.current = { frameSource, slideCount: shell.slideCount, revision, onError, onExit: shell.onExit };
  const own = useMemo(() => shared ? null : createSlideshowSession({
    slides: () => Array.from({ length: latest.current.slideCount }, (_, index) => ({ id: String(index), transition: null })),
    frame: (index) => latest.current.frameSource(index),
    revision: (index) => latest.current.revision(index),
    fontCoverage,
    onError: (error) => { latest.current.onError(error); latest.current.onExit(false); },
  }), [shared, fontCoverage]);
  const session = shared ?? own!;
  const controller = session.controller;
  useEffect(() => () => own?.dispose(), [own]);
  useLayoutEffect(() => {
    if (controller.getSnapshot().running) return;
    const run = controller.start(shell.startIndex);
    return () => controller.stop(run);
  }, [controller]);
  useEffect(() => { controller.refresh(); }, [controller, shell.slideCount]);
  useEffect(() => subscribeRevision(() => session.repaint()), [session, subscribeRevision]);
  const snapshot = useSyncExternalStore(controller.subscribe, controller.getSnapshot, controller.getSnapshot);
  const shown = useRef(false);
  useEffect(() => {
    if (snapshot.running) shown.current = true;
    else if (shown.current) latest.current.onExit(false);
  }, [snapshot.running]);
  const navigation = {
    index: snapshot.running ? snapshot.index : Math.max(0, Math.min(shell.startIndex, shell.slideCount - 1)),
    count: snapshot.running ? snapshot.count : shell.slideCount,
    next: (click: boolean) => controller.next({ click }),
    previous: () => controller.previous(),
    go: (index: number) => controller.goTo(index),
  };
  return (
    <PresentationShell {...shell} navigation={navigation}>
      {(index, viewport, exit, go) => (
        <PeerlessSlide
          mediaSource={mediaSource}
          playLabel={playLabel}
          pauseLabel={pauseLabel}
          go={go}
          slideIndex={slideIndex}
          session={session}
          slideId={snapshot.slideId}
          index={index}
          viewport={viewport}
          slideCount={navigation.count}
          onExit={exit}
        />
      )}
    </PresentationShell>
  );
}

function PeerlessSlide({
  mediaSource,
  playLabel,
  pauseLabel,
  go,
  slideIndex,
  session,
  slideId,
  index,
  viewport,
  slideCount,
  onExit,
}: {
  mediaSource: SlideMediaSource | undefined;
  playLabel: string;
  pauseLabel: string;
  go: (index: number) => void;
  slideIndex: (slideId: string) => number | null;
  session: SlideshowSession;
  slideId: string | null;
  index: number;
  viewport: { width: number; height: number };
  slideCount: number;
  onExit: () => void;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [links, setLinks] = useState<{ slideId: string | null; scale: number; hotspots: SlideLinkHotspot[];
    media: SlideMediaSpot[] }>({ slideId: null, scale: 1, hotspots: [], media: [] });
  const box = useRef(viewport);
  box.current = viewport;

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || slideCount === 0 || viewport.width <= 0 || viewport.height <= 0) return;
    return session.attach(canvas, () => box.current, (painted, frame, scale) => setLinks((current) => {
      const media = slideMediaSpots(frame);
      const same = current.slideId === painted && current.scale === scale &&
        JSON.stringify(current.media) === JSON.stringify(media);
      return { slideId: painted, scale, hotspots: slideLinkHotspots(frame), media: same ? current.media : media };
    }));
  }, [session, slideCount, viewport.width > 0 && viewport.height > 0]);
  useEffect(() => { session.repaint(); }, [session, viewport]);

  const jump = (target: TextLinkTarget): number | null => {
    switch (target.kind) {
      case 'slide': return target.index;
      case 'slideId': return slideIndex(target.slideId);
      case 'jump': return target.jump === 'next' ? index + 1 : target.jump === 'previous' ? index - 1
        : target.jump === 'first' ? 0 : slideCount - 1;
      default: return null;
    }
  };
  const follow = (event: MouseEvent<HTMLAnchorElement>, target: TextLinkTarget) => {
    event.stopPropagation();
    if (target.kind === 'url') return;
    event.preventDefault();
    const next = jump(target);
    if (next !== null && next >= 0 && next < slideCount) go(next);
  };
  void onExit;
  return <div style={{ position: 'relative' }}>
    <canvas ref={canvasRef} style={{ display: 'block', pointerEvents: 'none' }} />
    {mediaSource && links.slideId !== null && links.slideId === slideId && links.media.length > 0 &&
      <PeerlessSlideMedia key={links.slideId} spots={links.media} scale={links.scale} source={mediaSource}
        playLabel={playLabel} pauseLabel={pauseLabel} />}
    {links.slideId !== null && links.slideId === slideId && links.hotspots.map((hotspot, position) => {
      const href = hotspot.target.kind === 'url' ? sanitizeHref(hotspot.target.href, slideLinkOptions) : '#';
      if (!href) return null;
      return <a key={position} href={href} tabIndex={-1} data-testid="pptx-slideshow-link"
        {...hotspot.target.kind === 'url' ? { target: '_blank', rel: 'noopener noreferrer' } : {}}
        onPointerDown={(event) => event.stopPropagation()} onPointerUp={(event) => event.stopPropagation()}
        onClick={(event) => follow(event, hotspot.target)}
        style={{ position: 'absolute', left: hotspot.x * links.scale, top: hotspot.y * links.scale,
          width: hotspot.width * links.scale, height: hotspot.height * links.scale, cursor: 'pointer' }} />;
    })}
  </div>;
}

const noSlide = () => null;

const idle = () => () => {};
const none = () => null;
