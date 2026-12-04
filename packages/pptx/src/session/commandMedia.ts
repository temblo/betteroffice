import type { PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import { findShape } from './commandShapes';
import { PICTURE_CONTENT_TYPES } from './commandCells';
import type { MediaDraft, MediaOptionsPatch, SlideSnapshot } from '../types';

/** The most bytes one video or audio file may hold, as the engine allows. */
export const MAX_MEDIA_BYTES = 32 * 1024 * 1024;
/** The video and audio types the editor adds. */
export const MEDIA_CONTENT_TYPES = ['video/mp4', 'video/webm', 'video/x-m4v', 'video/quicktime', 'audio/mpeg', 'audio/mp4',
  'audio/x-m4a', 'audio/wav', 'audio/x-wav', 'audio/ogg'];
const MAX_MEDIA_BASE64 = 4 * Math.ceil(MAX_MEDIA_BYTES / 3);
const MAX_PICTURE_BASE64 = 4 * Math.ceil(8 * 1024 * 1024 / 3);
const BASE64 = /^[A-Za-z0-9+/]+={0,2}$/;

function plainObject(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function milliseconds(value: unknown): boolean {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 86_400_000;
}

/** Whether `value` is a media options patch the engine takes. */
export function validMediaOptions(value: unknown): value is MediaOptionsPatch {
  return plainObject(value, ['play', 'loop', 'hideWhenStopped', 'volume', 'muted', 'trimStartMs', 'trimEndMs']) &&
    (value.play === undefined || value.play === 'onClick' || value.play === 'auto') &&
    ['loop', 'hideWhenStopped', 'muted'].every((key) => value[key] === undefined || typeof value[key] === 'boolean') &&
    (value.volume === undefined || typeof value.volume === 'number' && value.volume >= 0 && value.volume <= 1) &&
    ['trimStartMs', 'trimEndMs'].every((key) => value[key] === undefined || milliseconds(value[key]));
}

/** Whether a file's first bytes look like `contentType`, as the engine checks them. */
export function mediaSignature(contentType: string, head: Uint8Array): boolean {
  const ascii = (from: number, to: number) => String.fromCharCode(...head.subarray(from, to));
  switch (contentType.toLowerCase()) {
    case 'video/mp4': case 'video/x-m4v': case 'video/quicktime': case 'audio/mp4': case 'audio/x-m4a':
      return ['ftyp', 'moov', 'mdat', 'wide', 'free', 'skip'].includes(ascii(4, 8));
    case 'video/webm': return head[0] === 0x1a && head[1] === 0x45 && head[2] === 0xdf && head[3] === 0xa3;
    case 'audio/mpeg': return ascii(0, 3) === 'ID3' || head[0] === 0xff && ((head[1] ?? 0) & 0xe0) === 0xe0;
    case 'audio/wav': case 'audio/x-wav': return ascii(0, 4) === 'RIFF' && ascii(8, 12) === 'WAVE';
    case 'audio/ogg': return ascii(0, 4) === 'OggS';
    default: return false;
  }
}

function base64Head(value: string): Uint8Array {
  try {
    const binary = atob(value.slice(0, 24));
    return Uint8Array.from(binary, (character) => character.charCodeAt(0));
  } catch {
    return new Uint8Array();
  }
}

function validDraft(value: unknown, text: (value: unknown, limit?: number) => value is string): value is MediaDraft {
  if (!plainObject(value, ['name', 'rect', 'contentType', 'mediaBase64', 'poster', 'options', 'durationMs'])) return false;
  const { name, rect, contentType, mediaBase64, poster, options, durationMs } = value;
  return typeof contentType === 'string' && MEDIA_CONTENT_TYPES.includes(contentType.toLowerCase()) &&
    typeof mediaBase64 === 'string' && mediaBase64.length > 0 && mediaBase64.length <= MAX_MEDIA_BASE64 &&
    BASE64.test(mediaBase64) && mediaSignature(contentType, base64Head(mediaBase64)) &&
    (name === undefined || text(name, 1024)) &&
    (rect === undefined || plainObject(rect, ['x', 'y', 'width', 'height']) &&
      ['x', 'y'].every((key) => Number.isSafeInteger(rect[key])) &&
      ['width', 'height'].every((key) => Number.isSafeInteger(rect[key]) && (rect[key] as number) > 0)) &&
    (poster === undefined || plainObject(poster, ['contentType', 'mediaBase64']) && typeof poster.contentType === 'string' &&
      PICTURE_CONTENT_TYPES.includes(poster.contentType) && typeof poster.mediaBase64 === 'string' &&
      poster.mediaBase64.length > 0 && poster.mediaBase64.length <= MAX_PICTURE_BASE64 && BASE64.test(poster.mediaBase64)) &&
    (options === undefined || validMediaOptions(options)) &&
    (durationMs === undefined || milliseconds(durationMs));
}

/**
 * The invocation of `addMedia` or `setMediaOptions`, `null` for a refused one, `undefined` for
 * other methods. The engine still checks a file's bytes match its type.
 */
export function prepareMedia(handle: PresentationHandle, slide: SlideSnapshot, mutation: PresentationCommandMutation,
  text: (value: unknown, limit?: number) => value is string): (() => unknown) | null | undefined {
  if (mutation.method === 'addMedia') {
    const [, draft] = mutation.args as unknown[];
    return mutation.args.length === 2 && validDraft(draft, text) ? () => handle.addMedia(slide.id, draft) : null;
  }
  if (mutation.method !== 'setMediaOptions') return undefined;
  const [, shapeId, options] = mutation.args as unknown[];
  const shape = typeof shapeId === 'string' ? findShape(slide.shapes, shapeId) : null;
  return mutation.args.length === 3 && shape?.media && validMediaOptions(options)
    ? () => handle.setMediaOptions(slide.id, shape.id, options) : null;
}
