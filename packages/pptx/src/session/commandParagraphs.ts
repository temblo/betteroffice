import type {
  HyperlinkTarget, ParagraphPropertiesPatch, ParagraphSnapshot, ParagraphSpacing, SlideDisplayList, SlidePrimitive,
  StorySnapshot, TextBoxPrimitive,
} from '../types';
import type { PresentationCommandListState, PresentationCommandParagraphState } from './commandProtocol';

/** `ST_TextAutonumberScheme`. */
export const AUTONUMBER_SCHEMES: readonly string[] = [
  'alphaLcParenBoth', 'alphaUcParenBoth', 'alphaLcParenR', 'alphaUcParenR', 'alphaLcPeriod', 'alphaUcPeriod',
  'arabicParenBoth', 'arabicParenR', 'arabicPeriod', 'arabicPlain', 'romanLcParenBoth', 'romanUcParenBoth',
  'romanLcParenR', 'romanUcParenR', 'romanLcPeriod', 'romanUcPeriod', 'circleNumDbPlain', 'circleNumWdBlackPlain',
  'circleNumWdWhitePlain', 'arabicDbPeriod', 'arabicDbPlain', 'ea1ChsPeriod', 'ea1ChsPlain', 'ea1ChtPeriod',
  'ea1ChtPlain', 'ea1JpnChsDbPeriod', 'ea1JpnKorPlain', 'ea1JpnKorPeriod', 'arabic1Minus', 'arabic2Minus',
  'hebrew2Minus', 'thaiAlphaPeriod', 'thaiAlphaParenR', 'thaiAlphaParenBoth', 'thaiNumPeriod', 'thaiNumParenR',
  'thaiNumParenBoth', 'hindiAlphaPeriod', 'hindiNumPeriod', 'hindiNumParenR', 'hindiAlpha1Period',
];

export const MAX_LIST_LEVEL = 8;
const MAX_POINTS = 1584;
const MAX_MULTIPLE = 132;
const MAX_HREF_UNITS = 2048;
const LINK_SCHEMES = new Set(['http', 'https', 'mailto', 'tel']);
/** The height of one line as a multiple of the font size, as the renderer spaces percentages. */
const SINGLE_LINE_PITCH = 1.2;

function record(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function only(value: Record<string, unknown>, keys: readonly string[]): boolean {
  return Object.keys(value).every((key) => keys.includes(key));
}

function points(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= MAX_POINTS;
}

function validText(value: unknown, limit: number): value is string {
  return typeof value === 'string' && value.length > 0 && value.length <= limit &&
    !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff￾￿]/u.test(value);
}

/** The shape the engine accepts; it checks values again. */
export function validParagraphProperties(value: unknown): value is ParagraphPropertiesPatch {
  if (!record(value) || !only(value, ['bullet', 'numbering', 'level', 'levelDelta', 'lineSpacing', 'spaceBeforePt', 'spaceAfterPt'])) return false;
  const { bullet, numbering, level, levelDelta, lineSpacing, spaceBeforePt, spaceAfterPt } = value;
  if (bullet !== undefined && numbering !== undefined) return false;
  if (bullet !== undefined && bullet !== null && !(record(bullet) && only(bullet, ['char', 'font']) &&
    typeof bullet.char === 'string' && [...bullet.char].length === 1 && /\S/u.test(bullet.char) &&
    validText(bullet.char, 2) && (bullet.font === undefined || validText(bullet.font, 128) && /\S/u.test(bullet.font)))) return false;
  if (numbering !== undefined && numbering !== null && !(record(numbering) && only(numbering, ['scheme', 'startAt']) &&
    typeof numbering.scheme === 'string' && AUTONUMBER_SCHEMES.includes(numbering.scheme) &&
    (numbering.startAt === undefined || Number.isSafeInteger(numbering.startAt) &&
      (numbering.startAt as number) >= 1 && (numbering.startAt as number) <= 32767))) return false;
  if (level !== undefined && levelDelta !== undefined) return false;
  if (level !== undefined && !(Number.isSafeInteger(level) && (level as number) >= 0 && (level as number) <= MAX_LIST_LEVEL)) return false;
  if (levelDelta !== undefined && !(Number.isSafeInteger(levelDelta) && Math.abs(levelDelta as number) <= MAX_LIST_LEVEL)) return false;
  if (lineSpacing !== undefined) {
    if (!record(lineSpacing) || Object.keys(lineSpacing).length !== 1) return false;
    const { multiple, points: exact } = lineSpacing;
    const valid = typeof multiple === 'number' ? Number.isFinite(multiple) && multiple > 0 && multiple <= MAX_MULTIPLE
      : points(exact) && (exact as number) > 0;
    if (!valid) return false;
  }
  return (spaceBeforePt === undefined || points(spaceBeforePt)) && (spaceAfterPt === undefined || points(spaceAfterPt));
}

/** A web, mail or phone address, the schemes the slideshow opens, or a slide id; `null` removes links. */
export function validHyperlink(value: unknown): value is HyperlinkTarget | null {
  if (value === null) return true;
  if (!record(value)) return false;
  if (value.kind === 'slide') return only(value, ['kind', 'slideId']) && validText(value.slideId, 256);
  if (value.kind !== 'url' || !only(value, ['kind', 'href']) || !validText(value.href, MAX_HREF_UNITS) ||
    /\s/u.test(value.href as string)) return false;
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(value.href as string)?.[1]?.toLowerCase();
  return scheme !== undefined && LINK_SCHEMES.has(scheme);
}

function listOf(paragraph: ParagraphSnapshot): PresentationCommandListState {
  let bullet: { type: string; value?: string; scheme?: string; startAt?: number } | null = null;
  try { bullet = paragraph.bulletJson ? JSON.parse(paragraph.bulletJson) : null; } catch { bullet = null; }
  if (bullet?.type === 'character' && typeof bullet.value === 'string') {
    const font = paragraph.bulletFont?.type === 'typeface' ? paragraph.bulletFont.value : null;
    return { kind: 'bullet', char: bullet.value, font };
  }
  if (bullet?.type === 'autoNumber' && typeof bullet.scheme === 'string') {
    return { kind: 'number', scheme: bullet.scheme, startAt: bullet.startAt ?? 1 };
  }
  return { kind: 'none' };
}

/** Space in points; a percentage counts lines of the paragraph's largest text, as it is drawn. */
function spacingPoints(spacing: ParagraphSpacing | undefined, paragraph: ParagraphSnapshot): number | null {
  if (!spacing) return 0;
  if (spacing.type === 'points') return spacing.value;
  const size = Math.max(0, ...paragraph.runs.map((run) => run.style.fontSizePt ?? 0));
  return size > 0 ? Math.round(spacing.value * SINGLE_LINE_PITCH * size * 10) / 10 : null;
}

function lineSpacingOf(spacing: ParagraphSpacing | undefined): PresentationCommandParagraphState['lineSpacing'] {
  if (!spacing) return { multiple: 1 };
  return spacing.type === 'percent' ? { multiple: spacing.value } : { points: spacing.value };
}

function same<T>(values: readonly T[]): T | null {
  const first = JSON.stringify(values[0]);
  return values.every((value) => JSON.stringify(value) === first) ? values[0]! : null;
}

/** The touched paragraphs' state, read from a formatting snapshot that holds effective values. */
export function paragraphState(story: StorySnapshot, start: number, end: number): PresentationCommandParagraphState | null {
  const touched: ParagraphSnapshot[] = [];
  let offset = 0;
  for (const paragraph of story.paragraphs) {
    const paragraphStart = offset;
    offset += paragraph.runs.reduce((length, run) => length + run.text.length, 0);
    if (start === end ? start >= paragraphStart && start <= offset : start <= offset && end > paragraphStart) touched.push(paragraph);
    offset += 1;
  }
  if (touched.length === 0) return null;
  const levels = touched.map((paragraph) => paragraph.level);
  return {
    list: same(touched.map(listOf)),
    levels: { min: Math.min(...levels), max: Math.max(...levels) },
    lineSpacing: same(touched.map((paragraph) => lineSpacingOf(paragraph.lineSpacing))),
    spaceBefore: same(touched.map((paragraph) => spacingPoints(paragraph.spaceBefore, paragraph))),
    spaceAfter: same(touched.map((paragraph) => spacingPoints(paragraph.spaceAfter, paragraph))),
  };
}

export interface LinkSpan { start: number; end: number; target: HyperlinkTarget | null }

function findTextBox(primitives: readonly SlidePrimitive[], storyId: string): TextBoxPrimitive | undefined {
  for (const primitive of primitives) {
    if (primitive.kind === 'textBox' && primitive.storyId === storyId) return primitive;
    if ((primitive.kind === 'table' || primitive.kind === 'chart') && primitive.primitives) {
      const found = findTextBox(primitive.primitives, storyId);
      if (found) return found;
    }
  }
  return undefined;
}

/** The story's links as the slide draws them, the file's and edited ones, in story offsets. */
export function storyLinks(list: SlideDisplayList, storyId: string, slideIds: readonly string[]): LinkSpan[] {
  const box = findTextBox(list.primitives, storyId);
  if (!box) return [];
  const spans: LinkSpan[] = [];
  let offset = 0;
  for (const paragraph of box.paragraphs) {
    for (const link of paragraph.links ?? []) {
      const target: HyperlinkTarget | null = link.target.kind === 'url' ? { kind: 'url', href: link.target.href }
        : link.target.kind === 'slideId' ? { kind: 'slide', slideId: link.target.slideId }
          : link.target.kind === 'slide' && slideIds[link.target.index] !== undefined
            ? { kind: 'slide', slideId: slideIds[link.target.index]! } : null;
      spans.push({ start: offset + link.start, end: offset + link.end, target });
    }
    offset += paragraph.runs.reduce((length, run) => length + run.text.length, 0) + 1;
  }
  return spans;
}

/** The link at a caret, its edges included. */
export function linkExtent(spans: readonly LinkSpan[], caret: number): LinkSpan | null {
  return spans.find((span) => span.start <= caret && caret <= span.end) ?? null;
}

/** One target across the range, `null` without links, `mixed` otherwise. */
export function linkState(spans: readonly LinkSpan[], start: number, end: number): HyperlinkTarget | 'mixed' | null {
  if (start === end) {
    const span = linkExtent(spans, start);
    return span ? span.target ?? 'mixed' : null;
  }
  const covering = spans.filter((span) => span.start < end && start < span.end);
  if (covering.length === 0) return null;
  const covered = covering.reduce((length, span) => length + Math.min(end, span.end) - Math.max(start, span.start), 0);
  const target = same(covering.map((span) => span.target));
  return covered === end - start && target ? target : 'mixed';
}
