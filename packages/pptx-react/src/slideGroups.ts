import type { PptxCommandAdmissionCode } from './commands/createPptxCommandStore';

/** @internal Why a slide group action cannot run against the deck's slides, or null when it can. */
export function slideGroupRefusal(live: readonly string[], slideIds: unknown, action: 'move' | 'duplicate' | 'delete',
  toIndex?: unknown, section?: { id: unknown; sections: readonly { id: string; slideIds: readonly string[] }[] }):
  PptxCommandAdmissionCode | null {
  if (!Array.isArray(slideIds) || !slideIds.length || slideIds.some((id) => typeof id !== 'string') ||
    new Set(slideIds).size !== slideIds.length) return 'invalid-arguments';
  const known = new Set(live);
  if (slideIds.some((id) => !known.has(id))) return 'target-changed';
  if (action === 'delete' && slideIds.length >= live.length) return 'last-slide';
  if (action === 'move' && !(typeof toIndex === 'number' && Number.isSafeInteger(toIndex) && toIndex >= 0 &&
    toIndex <= live.length - slideIds.length)) return 'invalid-arguments';
  if (action === 'move' && section && section.id !== undefined) {
    const at = section.sections.findIndex((entry) => entry.id === section.id);
    if (typeof section.id !== 'string' || at < 0) return 'target-changed';
    const staying = (ids: readonly string[]) => ids.filter((id) => !slideIds.includes(id)).length;
    const start = section.sections.slice(0, at).reduce((sum, entry) => sum + staying(entry.slideIds), 0);
    const end = start + staying(section.sections[at]!.slideIds);
    if ((toIndex as number) < start || (toIndex as number) > end) return 'invalid-arguments';
  }
  return null;
}
