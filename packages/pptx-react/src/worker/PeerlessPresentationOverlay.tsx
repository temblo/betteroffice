import { paintSlide, sizeCanvasForSlide } from '@betteroffice/pptx';
import type { CanvasImageResolver, PaintFontCoverage, SlideDisplayList, TextLinkTarget } from '@betteroffice/pptx';
import { useEffect, useRef, useState, useSyncExternalStore, type MouseEvent } from 'react';
import { sanitizeHref } from '../../../../shared/safeHref';
import { PresentationShell, type PresentationShellProps } from '../components/PresentationShell';
import { slideLinkOptions } from './slideMirror';
import { slideLinkHotspots, type SlideLinkHotspot } from './slideLinkHotspots';

type FrameSource = (index: number) => Promise<{ frame: SlideDisplayList; resolveImage: CanvasImageResolver; release(): void }>;

export function PeerlessPresentationOverlay({
  frameSource,
  fontCoverage,
  subscribeRevision = idle,
  revision = none,
  slideIndex = noSlide,
  onError,
  ...shell
}: PresentationShellProps & {
  frameSource: FrameSource;
  fontCoverage?: PaintFontCoverage;
  subscribeRevision?: (listener: () => void) => () => void;
  revision?: (index: number) => string | null;
  /** The deck position of a slide id, for links an edit made. */
  slideIndex?: (slideId: string) => number | null;
  onError: (error: unknown) => void;
}) {
  return (
    <PresentationShell {...shell}>
      {(index, viewport, exit, go) => (
        <PeerlessSlide
          go={go}
          slideIndex={slideIndex}
          frameSource={frameSource}
          fontCoverage={fontCoverage}
          subscribeRevision={subscribeRevision}
          revision={revision}
          index={index}
          viewport={viewport}
          slideCount={shell.slideCount}
          onExit={exit}
          onError={onError}
        />
      )}
    </PresentationShell>
  );
}

function PeerlessSlide({
  go,
  slideIndex,
  frameSource,
  fontCoverage,
  subscribeRevision,
  revision,
  index,
  viewport,
  slideCount,
  onExit,
  onError,
}: {
  go: (index: number) => void;
  slideIndex: (slideId: string) => number | null;
  frameSource: FrameSource;
  fontCoverage?: PaintFontCoverage;
  subscribeRevision: (listener: () => void) => () => void;
  revision: (index: number) => string | null;
  index: number;
  viewport: { width: number; height: number };
  slideCount: number;
  onExit: () => void;
  onError: (error: unknown) => void;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [links, setLinks] = useState<{ index: number; scale: number; hotspots: SlideLinkHotspot[] }>(
    { index: -1, scale: 1, hotspots: [] });
  const callbacks = useRef({ onExit, onError });
  callbacks.current = { onExit, onError };
  const slideRevision = useSyncExternalStore(subscribeRevision, () => revision(index), () => revision(index));

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || slideCount === 0 || viewport.width <= 0 || viewport.height <= 0)
      return;
    let cancelled = false;
    const paint = async () => {
      const supplied = await frameSource(index);
      const frame = supplied.frame;
      try {
        if (cancelled) return;
        const buffer = document.createElement('canvas');
        const context = buffer.getContext('2d');
        if (!context) return;
        const scale = Math.min(
          viewport.width / frame.width,
          viewport.height / frame.height
        );
        const dpr = window.devicePixelRatio || 1;
        sizeCanvasForSlide(buffer, frame, dpr, scale);
        await paintSlide(context, frame, dpr, scale, { resolveImage: supplied.resolveImage, fontCoverage });
        if (cancelled) return;
        sizeCanvasForSlide(canvas, frame, dpr, scale);
        canvas.getContext('2d')?.drawImage(buffer, 0, 0);
        setLinks({ index, scale, hotspots: slideLinkHotspots(frame) });
      } finally { supplied.release(); }
    };
    void paint().catch((error: unknown) => {
      if (!cancelled) {
        callbacks.current.onError(error);
        callbacks.current.onExit();
      }
    });
    return () => {
      cancelled = true;
    };
  }, [frameSource, fontCoverage, index, slideCount, viewport, slideRevision]);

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
  return <div style={{ position: 'relative' }}>
    <canvas ref={canvasRef} style={{ display: 'block', pointerEvents: 'none' }} />
    {links.index === index && links.hotspots.map((hotspot, position) => {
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
