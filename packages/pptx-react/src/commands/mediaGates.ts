import { MAX_MEDIA_BYTES, MEDIA_CONTENT_TYPES } from '@betteroffice/pptx';
import { documentGate, reviewGate, slideGate, writeGate, type PptxCommandEnvironment,
  type PptxCommandEvaluation } from './evaluate';
import type { PptxCommandId } from './types';

const MEDIA_COMMANDS = new Set<PptxCommandId>(['insertMedia', 'mediaOptions']);
const MAX_POSTER_BYTES = 8 * 1024 * 1024;
const POSTER_TYPES = ['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp'];

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function milliseconds(value: unknown): boolean {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 86_400_000;
}

/** Whether `value` holds only media options the engine takes. */
export function validMediaOptionsArgs(value: unknown): boolean {
  return isRecord(value) && Object.entries(value).every(([key, option]) => {
    switch (key) {
      case 'play': return option === 'onClick' || option === 'auto';
      case 'loop': case 'hideWhenStopped': case 'muted': return typeof option === 'boolean';
      case 'volume': return typeof option === 'number' && option >= 0 && option <= 1;
      case 'trimStartMs': case 'trimEndMs': return milliseconds(option);
      default: return false;
    }
  });
}

function validArgs(id: PptxCommandId, args: unknown): boolean {
  if (args === undefined) return true;
  if (id === 'mediaOptions') return validMediaOptionsArgs(args);
  if (!isRecord(args)) return false;
  const { contentType, bytes, poster, options, durationMs, name } = args;
  return typeof contentType === 'string' && MEDIA_CONTENT_TYPES.includes(contentType.toLowerCase()) &&
    bytes instanceof ArrayBuffer && bytes.byteLength > 0 && bytes.byteLength <= MAX_MEDIA_BYTES &&
    (poster === undefined || isRecord(poster) && typeof poster.contentType === 'string' &&
      POSTER_TYPES.includes(poster.contentType) && poster.bytes instanceof ArrayBuffer && poster.bytes.byteLength > 0 &&
      poster.bytes.byteLength <= MAX_POSTER_BYTES) &&
    (options === undefined || validMediaOptionsArgs(options)) &&
    (durationMs === undefined || milliseconds(durationMs)) &&
    (name === undefined || typeof name === 'string' && name.length <= 1024);
}

/** @internal Gates of the media commands; other ids are left to the built-in gate. */
export function pptxMediaGates(id: PptxCommandId, args: unknown, env: PptxCommandEnvironment): PptxCommandEvaluation | undefined {
  if (!MEDIA_COMMANDS.has(id)) return undefined;
  if (!validArgs(id, args)) return { gate: documentGate(env) ?? 'invalid-arguments' };
  if (id === 'insertMedia') return { gate: writeGate(env) ?? reviewGate(env) ?? slideGate(env), value: null };
  const media = env.shape?.media ?? null;
  return { gate: writeGate(env) ?? reviewGate(env) ?? (media ? null : 'media-required'),
    value: media ? { kind: media.kind, ...media.options } : null } as PptxCommandEvaluation;
}
