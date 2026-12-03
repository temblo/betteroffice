import type { PptxCommandAdmissionCode } from './commands/createPptxCommandStore';

/** @internal Why a slide group action cannot run against the deck's slides, or null when it can. */
export function slideGroupRefusal(live: readonly string[], slideIds: unknown, action: 'move' | 'duplicate' | 'delete',
  toIndex?: unknown): PptxCommandAdmissionCode | null {
  if (!Array.isArray(slideIds) || !slideIds.length || slideIds.some((id) => typeof id !== 'string') ||
    new Set(slideIds).size !== slideIds.length) return 'invalid-arguments';
  const known = new Set(live);
  if (slideIds.some((id) => !known.has(id))) return 'target-changed';
  if (action === 'delete' && slideIds.length >= live.length) return 'last-slide';
  if (action === 'move' && !(typeof toIndex === 'number' && Number.isSafeInteger(toIndex) && toIndex >= 0 &&
    toIndex <= live.length - slideIds.length)) return 'invalid-arguments';
  return null;
}
