import type { SlideMediaSource } from './PeerlessSlideMedia';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/**
 * @internal Addresses of a deck's media files for a slideshow's players, read from the worker
 * once per file and released together.
 */
export function peerlessMediaSource(run: PeerlessPresentation): { source: SlideMediaSource; release(): void } {
  const urls = new Map<string, Promise<string | null>>();
  let released = false;
  const source: SlideMediaSource = (asset, contentType) => {
    if (released) return Promise.resolve(null);
    let url = urls.get(asset);
    if (!url) {
      url = (async () => {
        const bytes = await run.client.access?.('mediaFile', asset);
        if (!bytes || released || typeof URL.createObjectURL !== 'function') return null;
        const copy = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        return URL.createObjectURL(new Blob([copy.buffer], { type: contentType ?? '' }));
      })().catch(() => null);
      urls.set(asset, url);
    }
    return url;
  };
  return {
    source,
    release() {
      released = true;
      for (const url of urls.values()) void url.then((address) => { if (address) URL.revokeObjectURL(address); });
      urls.clear();
    },
  };
}
