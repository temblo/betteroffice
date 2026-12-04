import type { HyperlinkTarget, LineDash, LineEndType, ParagraphAlignment } from '@betteroffice/pptx';
import type {
  PresentationCommandAltTextState, PresentationCommandArrangementState, PresentationCommandChartState, PresentationCommandPictureState,
  PresentationCommandTableState,
} from '@betteroffice/pptx/worker';
import type { TFunction, TranslationKey } from '@betteroffice/pptx-i18n';
import {
  adjustmentLimit,
  primaryAdjustment,
  shapePresetFromTool,
  SHAPE_PRESETS,
  type PptxEditorTool,
  type PptxZoom,
} from '../components/toolbarTypes';
import type { PptxDesignEnvironment } from './designGates';
import type { PptxMotionEnvironment } from './motionGates';
import type { PptxReviewEnvironment } from './reviewGates';
import type {
  CommandReason,
  PptxAlignment,
  PptxBulletStyle,
  PptxLineEnds,
  PptxLineSpacing,
  PptxCommandArgs,
  PptxCommandDisabledCode,
  PptxCommandFailureCode,
  PptxCommandId,
  PptxCommandOption,
  PptxCommandState,
  PptxCommandValues,
} from './types';

/** A selector choice before its own state is evaluated. */
export type PptxCommandChoice<K extends PptxCommandId> = Omit<PptxCommandOption<K>, 'state'>;

/** Formatting of the text a command applies to. */
export interface PptxTextEnvironment {
  /** A collapsed caret, a text range, or the whole story of a selected shape. */
  kind: 'caret' | 'range' | 'shape';
  bold: boolean | 'mixed';
  italic: boolean | 'mixed';
  underline: boolean | 'mixed';
  strikethrough?: boolean | 'mixed';
  /** `null` when mixed. */
  fontFamily: string | null;
  /** Points; `null` when mixed. */
  fontSize: number | null;
  /** `#rrggbb`; `null` when mixed. */
  color: string | null;
  /** `null` when the paragraphs differ. */
  alignment: ParagraphAlignment | null;
  /** The paragraphs' list marker; `null` when they differ. */
  list?: PptxListEnvironment | null;
  /** The lowest and highest list level selected. */
  levels?: { min: number; max: number } | null;
  /** `null` when the paragraphs differ. */
  lineSpacing?: PptxLineSpacing | null;
  /** Points; `null` when the paragraphs differ or use a percentage. */
  spaceBefore?: number | null;
  spaceAfter?: number | null;
  /** `#rrggbb`, `none`, or `null` when the text mixes highlights. */
  highlight?: string | null;
  /** The text's link, `mixed` when it varies, `null` without one. */
  link?: HyperlinkTarget | 'mixed' | null;
}

/** A list marker as the command gate reads it. */
export type PptxListEnvironment =
  | { kind: 'none' }
  | { kind: 'bullet'; char: string; font: string | null }
  | { kind: 'number'; scheme: string; startAt: number };

/** The selected object. */
export interface PptxShapeEnvironment {
  /** Fill, outline and adjustments apply: a preset shape, not a picture or frame. */
  formattable: boolean;
  geometry: string | null;
  fill: string | null;
  stroke: string | null;
  strokeWidth: number | null;
  adjustments: Readonly<Record<string, number>>;
  /** Paint position among its siblings; `null` when unknown. */
  order: { index: number; count: number } | null;
  /** Every selected shape's geometry and structure. */
  arrangement?: PresentationCommandArrangementState;
  /** One selected picture's crop. */
  picture?: PresentationCommandPictureState | null;
  /** One selected shape's alternative text. */
  altText?: PresentationCommandAltTextState | null;
  /** One selected chart. */
  chart?: PresentationCommandChartState | null;
  /** One selected media shape. */
  media?: import('@betteroffice/pptx').MediaSnapshot | null;
}

export interface PptxProposalEnvironment {
  id: string;
  label: string;
  stale: boolean;
}

/** The proposal review the canvas shows. */
export interface PptxCanvasReviewEnvironment {
  /** Proposals touching the current slide, in canvas order. */
  available: readonly PptxProposalEnvironment[];
  selectedId: string | null;
  /** The canvas shows the diff rather than the editable slide. */
  diff: boolean;
}

/** Inputs of the command gate; the editor reads them live before execution. */
export interface PptxCommandEnvironment {
  status: 'ready' | 'loading' | 'empty' | 'unavailable';
  readOnly: boolean;
  /** The canvas shows a proposal diff instead of the editable slide. */
  reviewing: boolean;
  pendingInput: boolean;
  canUndo: boolean;
  canRedo: boolean;
  /** The current slide, or `null` in a deck without slides. */
  slide: { id: string; layoutPartPath: string | null } | null;
  slideCount?: number;
  table?: PresentationCommandTableState | null;
  /** The deck's theme, as the theme commands report it. */
  theme?: import('@betteroffice/pptx').DeckTheme | null;
  clipboardRead?: boolean;
  clipboardWrite?: boolean;
  layouts: readonly PptxCommandChoice<'insertSlide'>[];
  /** `'unsupported'` when the text target could not be read. */
  text: PptxTextEnvironment | 'unsupported' | null;
  shape: PptxShapeEnvironment | null;
  tool: PptxEditorTool;
  zoom: PptxZoom;
  fontFamilies: readonly string[];
  fontSizes: readonly number[];
  /** `null` when this editor cannot hold proposals. */
  proposals: {
    open: boolean;
    pending: readonly PptxProposalEnvironment[];
    canvas: PptxCanvasReviewEnvironment;
  } | null;
  /** The slides, sections, layouts and size the slide design commands read. */
  design?: PptxDesignEnvironment;
  /** The transitions, effects and selection the transition and animation commands read. */
  motion?: PptxMotionEnvironment;
  /** The comments, selection and author the comment commands read. */
  review?: PptxReviewEnvironment;
  /** A host-owned binding without a handler for `id`. */
  hostDisabled?(id: PptxCommandId): boolean;
  /** Gates for commands the binding brings along; `undefined` leaves `id` to the built-in gate. */
  gates?(id: PptxCommandId, args: unknown, env: PptxCommandEnvironment): PptxCommandEvaluation | undefined;
  translate: TFunction;
}

const REASON_KEYS: Record<PptxCommandFailureCode, TranslationKey> = {
  'clipboard-unavailable': 'commands.reasons.clipboardUnavailable',
  'table-required': 'commands.reasons.tableRequired',
  'last-slide': 'commands.reasons.lastSlide',
  'editor-unavailable': 'commands.reasons.editorUnavailable',
  'document-loading': 'commands.reasons.documentLoading',
  'no-document': 'commands.reasons.noDocument',
  'read-only': 'commands.reasons.readOnly',
  'nothing-to-undo': 'commands.reasons.nothingToUndo',
  'nothing-to-redo': 'commands.reasons.nothingToRedo',
  'text-selection-required': 'commands.reasons.textSelectionRequired',
  'shape-required': 'commands.reasons.shapeRequired',
  'slide-required': 'commands.reasons.slideRequired',
  'unsupported-selection': 'commands.reasons.unsupportedSelection',
  'invalid-layout': 'commands.reasons.invalidLayout',
  'invalid-adjustment': 'commands.reasons.invalidAdjustment',
  'z-order-boundary': 'commands.reasons.zOrderBoundary',
  'list-level-boundary': 'commands.reasons.listLevelBoundary',
  'range-required': 'commands.reasons.rangeRequired',
  'more-shapes-required': 'commands.reasons.moreShapesRequired',
  'group-required': 'commands.reasons.groupRequired',
  'cell-range-required': 'commands.reasons.cellRangeRequired',
  'merged-cell-required': 'commands.reasons.mergedCellRequired',
  'picture-required': 'commands.reasons.pictureRequired',
  'chart-required': 'commands.reasons.chartRequired',
  'media-required': 'commands.reasons.mediaRequired',
  'media-unavailable': 'commands.reasons.mediaUnavailable',
  'chart-not-editable': 'commands.reasons.chartNotEditable',
  'master-view': 'commands.reasons.masterView',
  'section-required': 'commands.reasons.sectionRequired',
  'animation-required': 'commands.reasons.animationRequired',
  'comment-required': 'commands.reasons.commentRequired',
  'comment-author-required': 'commands.reasons.commentAuthorRequired',
  'not-comment-author': 'commands.reasons.notCommentAuthor',
  'match-not-replaceable': 'commands.reasons.matchNotReplaceable',
  'legacy-comments': 'commands.reasons.legacyComments',
  'image-too-large': 'paste.imageTooLarge',
  'image-unsupported': 'paste.imageUnsupported',
  'paste-too-long': 'paste.textTooLong',
  'review-active': 'commands.reasons.reviewActive',
  'preview-pending': 'commands.reasons.previewPending',
  'preview-failed': 'commands.reasons.previewFailed',
  'proposal-stale': 'commands.reasons.proposalStale',
  'proposal-not-found': 'commands.reasons.proposalNotFound',
  'proposals-unavailable': 'commands.reasons.proposalsUnavailable',
  'host-disabled': 'commands.reasons.hostDisabled',
  'unsupported-command': 'commands.reasons.unsupportedCommand',
  'invalid-arguments': 'commands.reasons.invalidArguments',
  'permission-denied': 'commands.reasons.permissionDenied',
  'unsupported-policy': 'commands.reasons.unsupportedPolicy',
  'plugin-unavailable': 'commands.reasons.pluginUnavailable',
  aborted: 'commands.reasons.aborted',
  'input-failed': 'commands.reasons.inputFailed',
  'document-replaced': 'commands.reasons.documentReplaced',
  'target-changed': 'commands.reasons.targetChanged',
  'gesture-active': 'commands.reasons.gestureActive',
  'command-failed': 'commands.reasons.commandFailed',
};

/** A localized reason; without an editor the message is English. */
export function commandReason<Code extends PptxCommandFailureCode>(
  code: Code,
  env: Pick<PptxCommandEnvironment, 'translate'> | null,
  key: TranslationKey = REASON_KEYS[code]
): CommandReason<Code> {
  return {
    code,
    message: env
      ? env.translate(key)
      : code === 'editor-unavailable'
      ? 'The editor is not ready.'
      : code,
  };
}

type Gate = PptxCommandDisabledCode | null;

/** @internal */
export interface PptxCommandEvaluation<K extends PptxCommandId = PptxCommandId> {
  gate: Gate;
  reasonKey?: TranslationKey;
  active?: boolean | 'mixed';
  value?: PptxCommandValues[K];
  options?: readonly PptxCommandChoice<K>[];
}

type Evaluation<K extends PptxCommandId> = PptxCommandEvaluation<K>;

export const MIN_FONT_POINTS = 1;
export const MAX_FONT_POINTS = 400;
export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 5;
export const MAX_STROKE_POINTS = 1584;
export const ZOOM_LEVELS = [0.5, 0.75, 0.9, 1, 1.25, 1.5, 2] as const;
export const STROKE_WIDTHS = [1, 2, 3, 4, 8] as const;
export const DEFAULT_FONT_FAMILIES = [
  'Arial',
  'Calibri',
  'Cambria',
  'Georgia',
  'Roboto',
  'Times New Roman',
  'Verdana',
] as const;
export const DEFAULT_FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72] as const;
/** The size stepping starts from when the selection mixes sizes. */
export const FALLBACK_FONT_POINTS = 24;

const ALIGNMENTS: readonly { value: ParagraphAlignment; labelKey: TranslationKey }[] = [
  { value: 'l', labelKey: 'toolbar.align.left' },
  { value: 'ctr', labelKey: 'toolbar.align.center' },
  { value: 'r', labelKey: 'toolbar.align.right' },
  { value: 'just', labelKey: 'toolbar.align.justify' },
];

const Z_ORDER_MOVES = new Set(['front', 'forward', 'backward', 'back']);

/** PowerPoint's bullet gallery, drawn in the faces it names. */
export const BULLET_STYLES: readonly { style: PptxBulletStyle; labelKey: TranslationKey }[] = [
  { style: { char: '•', font: 'Arial' }, labelKey: 'commands.bullets.disc' },
  { style: { char: 'o', font: 'Courier New' }, labelKey: 'commands.bullets.circle' },
  { style: { char: '§', font: 'Wingdings' }, labelKey: 'commands.bullets.square' },
  { style: { char: 'q', font: 'Wingdings' }, labelKey: 'commands.bullets.hollowSquare' },
  { style: { char: 'Ø', font: 'Wingdings' }, labelKey: 'commands.bullets.arrow' },
  { style: { char: '–', font: 'Arial' }, labelKey: 'commands.bullets.dash' },
];
export const DEFAULT_BULLET: PptxBulletStyle = BULLET_STYLES[0]!.style;
/** Numbering schemes a picker offers, labelled by their first three markers. */
export const NUMBER_SCHEMES: readonly { scheme: string; label: string }[] = [
  { scheme: 'arabicPeriod', label: '1. 2. 3.' },
  { scheme: 'arabicParenR', label: '1) 2) 3)' },
  { scheme: 'romanUcPeriod', label: 'I. II. III.' },
  { scheme: 'alphaUcPeriod', label: 'A. B. C.' },
  { scheme: 'alphaLcParenR', label: 'a) b) c)' },
  { scheme: 'alphaLcPeriod', label: 'a. b. c.' },
  { scheme: 'romanLcPeriod', label: 'i. ii. iii.' },
];
export const DEFAULT_NUMBER_SCHEME = 'arabicPeriod';
export const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3] as const;
export const PARAGRAPH_SPACINGS = [0, 6, 12, 18, 24, 36] as const;
export const MAX_SPACING_POINTS = 1584;
export const MAX_LIST_LEVEL = 8;
export const EMU_PER_POINT = 12_700;
export const MAX_GEOMETRY_POINTS = 1_000_000;
/** How far a duplicate lands from its original, in EMU. */
export const DUPLICATE_OFFSET_EMU = 152_400;
export const OBJECT_ALIGNMENTS: readonly { value: PptxAlignment; labelKey: TranslationKey }[] = [
  { value: 'alignLeft', labelKey: 'toolbar.alignObjectsLeft' },
  { value: 'alignCenter', labelKey: 'toolbar.alignObjectsCenter' },
  { value: 'alignRight', labelKey: 'toolbar.alignObjectsRight' },
  { value: 'alignTop', labelKey: 'toolbar.alignObjectsTop' },
  { value: 'alignMiddle', labelKey: 'toolbar.alignObjectsMiddle' },
  { value: 'alignBottom', labelKey: 'toolbar.alignObjectsBottom' },
  { value: 'distributeHorizontally', labelKey: 'toolbar.distributeHorizontally' },
  { value: 'distributeVertically', labelKey: 'toolbar.distributeVertically' },
];
export const LINE_DASHES: readonly { dash: LineDash; labelKey: TranslationKey }[] = [
  { dash: 'solid', labelKey: 'toolbar.dashes.solid' },
  { dash: 'sysDot', labelKey: 'toolbar.dashes.sysDot' },
  { dash: 'sysDash', labelKey: 'toolbar.dashes.sysDash' },
  { dash: 'dash', labelKey: 'toolbar.dashes.dash' },
  { dash: 'dashDot', labelKey: 'toolbar.dashes.dashDot' },
  { dash: 'lgDash', labelKey: 'toolbar.dashes.lgDash' },
  { dash: 'lgDashDot', labelKey: 'toolbar.dashes.lgDashDot' },
  { dash: 'lgDashDotDot', labelKey: 'toolbar.dashes.lgDashDotDot' },
  { dash: 'dot', labelKey: 'toolbar.dashes.dot' },
  { dash: 'sysDashDot', labelKey: 'toolbar.dashes.sysDashDot' },
  { dash: 'sysDashDotDot', labelKey: 'toolbar.dashes.sysDashDotDot' },
];
export const LINE_ARROWS: readonly { value: PptxLineEnds; labelKey: TranslationKey }[] = [
  { value: { start: 'none', end: 'none' }, labelKey: 'toolbar.arrowStyles.none' },
  { value: { start: 'none', end: 'triangle' }, labelKey: 'toolbar.arrowStyles.end' },
  { value: { start: 'triangle', end: 'none' }, labelKey: 'toolbar.arrowStyles.start' },
  { value: { start: 'triangle', end: 'triangle' }, labelKey: 'toolbar.arrowStyles.both' },
  { value: { start: 'none', end: 'stealth' }, labelKey: 'toolbar.arrowStyles.stealth' },
  { value: { start: 'none', end: 'arrow' }, labelKey: 'toolbar.arrowStyles.open' },
  { value: { start: 'oval', end: 'triangle' }, labelKey: 'toolbar.arrowStyles.ovalStart' },
  { value: { start: 'diamond', end: 'diamond' }, labelKey: 'toolbar.arrowStyles.diamonds' },
];
const LINE_END_KINDS = new Set(['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow']);

/** `degrees` in 0..360. */
export function normalizedDegrees(degrees: number): number {
  return ((degrees % 360) + 360) % 360;
}
const AUTONUMBER_SCHEME = /^(alpha(Lc|Uc)(ParenBoth|ParenR|Period)|arabic(ParenBoth|ParenR|Period|Plain|DbPeriod|DbPlain|1Minus|2Minus)|roman(Lc|Uc)(ParenBoth|ParenR|Period)|circleNum(DbPlain|WdBlackPlain|WdWhitePlain)|ea1(ChsPeriod|ChsPlain|ChtPeriod|ChtPlain|JpnChsDbPeriod|JpnKorPlain|JpnKorPeriod)|hebrew2Minus|thai(Alpha|Num)(Period|ParenR|ParenBoth)|hindi(AlphaPeriod|NumPeriod|NumParenR|Alpha1Period))$/;

function sameBullet(a: PptxBulletStyle, b: PptxBulletStyle): boolean {
  return a.char === b.char && (a.font ?? null) === (b.font ?? null);
}

function sameSpacing(a: PptxLineSpacing, b: PptxLineSpacing): boolean {
  return 'multiple' in a && 'multiple' in b ? Math.abs(a.multiple - b.multiple) < 0.005
    : 'points' in a && 'points' in b && Math.abs(a.points - b.points) < 0.005;
}

function sameLink(a: HyperlinkTarget, b: HyperlinkTarget): boolean {
  return a.kind === 'url' && b.kind === 'url' ? a.href === b.href
    : a.kind === 'slide' && b.kind === 'slide' && a.slideId === b.slideId;
}

function validBullet(value: unknown): value is PptxBulletStyle {
  return isRecord(value) && typeof value.char === 'string' && [...value.char].length === 1 && /\S/u.test(value.char) &&
    (value.font === null || nonEmpty(value.font));
}

function validSpacing(value: unknown): value is PptxLineSpacing {
  if (!isRecord(value) || Object.keys(value).length !== 1) return false;
  return finite(value.multiple) ? value.multiple > 0 && value.multiple <= 132
    : finite(value.points) && value.points > 0 && value.points <= MAX_SPACING_POINTS;
}

function validLink(value: unknown): value is HyperlinkTarget | null {
  if (value === null) return true;
  if (!isRecord(value)) return false;
  if (value.kind === 'slide') return nonEmpty(value.slideId);
  return value.kind === 'url' && nonEmpty(value.href) && /^[a-z][a-z0-9+.-]*:/i.test(value.href) &&
    !/^(javascript|vbscript|data|file):/i.test(value.href);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function finite(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

function nonEmpty(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0;
}

function hex(value: unknown): value is string {
  return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
}

export function isEditorTool(value: unknown): value is PptxEditorTool {
  return (
    value === 'select' ||
    value === 'textBox' ||
    value === 'line' ||
    (typeof value === 'string' && shapePresetFromTool(value) !== null)
  );
}

/** The next size in `sizes` above or below `points`, stepping by one past either end. */
export function nextFontSize(points: number, sizes: readonly number[], direction: -1 | 1): number {
  if (direction > 0)
    return sizes.find((size) => size > points) ?? Math.min(MAX_FONT_POINTS, points + 1);
  return (
    [...sizes].reverse().find((size) => size < points) ?? Math.max(MIN_FONT_POINTS, points - 1)
  );
}

function validArgs<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K] | undefined): boolean {
  if (args === undefined) return true;
  const value = args as unknown;
  switch (id) {
    case 'fontFamily':
      return isRecord(value) && nonEmpty(value.family);
    case 'fontSize':
      return (
        isRecord(value) &&
        finite(value.points) &&
        value.points >= MIN_FONT_POINTS &&
        value.points <= MAX_FONT_POINTS
      );
    case 'fontSizeStep':
      return isRecord(value) && (value.direction === 'increase' || value.direction === 'decrease');
    case 'textColor':
      return isRecord(value) && hex(value.color);
    case 'alignment':
      return isRecord(value) && ALIGNMENTS.some((option) => option.value === value.value);
    case 'bulletList':
      return value === null || isRecord(value) && (value.bullet === null || validBullet(value.bullet));
    case 'numberedList':
      return value === null || isRecord(value) &&
        (value.scheme === null || typeof value.scheme === 'string' && AUTONUMBER_SCHEME.test(value.scheme)) &&
        (value.startAt === undefined || Number.isSafeInteger(value.startAt) && (value.startAt as number) >= 1 &&
          (value.startAt as number) <= 32767);
    case 'listLevel':
      return isRecord(value) && (value.direction === 'increase' || value.direction === 'decrease');
    case 'lineSpacing':
      return isRecord(value) && validSpacing(value.value);
    case 'spaceBefore':
    case 'spaceAfter':
      return isRecord(value) && finite(value.points) && value.points >= 0 && value.points <= MAX_SPACING_POINTS;
    case 'highlight':
      return isRecord(value) && (value.color === null || hex(value.color));
    case 'link':
      return isRecord(value) && validLink(value.target);
    case 'insertSlide':
      return (
        isRecord(value) &&
        (value.layoutPartPath === undefined ||
          value.layoutPartPath === null ||
          nonEmpty(value.layoutPartPath))
      );
    case 'tool':
      return isRecord(value) && isEditorTool(value.value);
    case 'shapeFill':
    case 'shapeStrokeColor':
      return isRecord(value) && (value.color === null || hex(value.color));
    case 'shapeStrokeWidth':
      return (
        isRecord(value) &&
        (value.points === null ||
          (finite(value.points) && value.points > 0 && value.points <= MAX_STROKE_POINTS))
      );
    case 'shapeAdjustment':
      return isRecord(value) && nonEmpty(value.name) && finite(value.value);
    case 'zOrder':
      return isRecord(value) && Z_ORDER_MOVES.has(value.value as string);
    case 'rotate':
      return isRecord(value) && (finite(value.by) && value.to === undefined || finite(value.to) && value.by === undefined);
    case 'flip':
      return isRecord(value) && (value.axis === 'horizontal' || value.axis === 'vertical');
    case 'align':
      return isRecord(value) && OBJECT_ALIGNMENTS.some((entry) => entry.value === value.value) &&
        (value.relative === undefined || value.relative === 'slide' || value.relative === 'selection');
    case 'shapeGeometry':
      return isRecord(value) && Object.entries(value).every(([key, entry]) => key === 'lockAspect'
        ? typeof entry === 'boolean'
        : ['x', 'y', 'width', 'height', 'rotation'].includes(key) && finite(entry) &&
          (key === 'width' || key === 'height' ? entry >= 0 && entry <= MAX_GEOMETRY_POINTS : Math.abs(entry) <= MAX_GEOMETRY_POINTS));
    case 'shapeStrokeDash':
      return isRecord(value) && LINE_DASHES.some((entry) => entry.dash === value.dash);
    case 'shapeArrows':
      return isRecord(value) && isRecord(value.value) && LINE_END_KINDS.has(value.value.start as string) &&
        LINE_END_KINDS.has(value.value.end as string);
    case 'zoom':
      return (
        isRecord(value) &&
        (value.scale === 'fit' ||
          (finite(value.scale) && value.scale >= MIN_ZOOM && value.scale <= MAX_ZOOM))
      );
    case 'proposalsPanel':
      return value === null || (isRecord(value) && typeof value.open === 'boolean');
    case 'proposalSelect':
    case 'proposalReject':
      return isRecord(value) && nonEmpty(value.proposalId);
    case 'proposalDiff':
      return isRecord(value) && typeof value.enabled === 'boolean';
    case 'proposalAccept':
      return (
        isRecord(value) &&
        nonEmpty(value.proposalId) &&
        (value.force === undefined || typeof value.force === 'boolean')
      );
    default:
      return value === null;
  }
}

/** @internal */
export function documentGate(env: PptxCommandEnvironment): Gate {
  switch (env.status) {
    case 'unavailable':
      return 'editor-unavailable';
    case 'loading':
      return 'document-loading';
    case 'empty':
      return 'no-document';
    default:
      return null;
  }
}

/** @internal */
export function writeGate(env: PptxCommandEnvironment): Gate {
  return documentGate(env) ?? (env.readOnly ? 'read-only' : null);
}

/** @internal */
export function slideGate(env: PptxCommandEnvironment): Gate {
  return env.slide ? null : 'slide-required';
}

/** @internal */
export function reviewGate(env: PptxCommandEnvironment): Gate {
  return env.reviewing ? 'review-active' : null;
}

/** @internal */
export function textGate(env: PptxCommandEnvironment): Gate {
  return (
    writeGate(env) ??
    reviewGate(env) ??
    (env.text === 'unsupported'
      ? 'unsupported-selection'
      : env.text
      ? null
      : 'text-selection-required')
  );
}

function shapeGate(env: PptxCommandEnvironment): Gate {
  if (writeGate(env)) return writeGate(env);
  if (env.reviewing) return 'review-active';
  if (!env.shape) return 'shape-required';
  return env.shape.formattable ? null : 'unsupported-selection';
}

function text(env: PptxCommandEnvironment): PptxTextEnvironment | null {
  return env.text && env.text !== 'unsupported' ? env.text : null;
}

function zOrderGate(
  env: PptxCommandEnvironment,
  move: PptxCommandArgs['zOrder']['value'] | undefined
): Gate {
  const base = writeGate(env) ?? reviewGate(env) ?? (env.shape ? null : 'shape-required');
  if (base) return base;
  const shapes = env.shape?.arrangement;
  if (shapes && (shapes.topLevelIds.length === 0 || shapes.topLevelIds.length !== shapes.shapeIds.length)) {
    return 'unsupported-selection';
  }
  if (shapes && shapes.shapeIds.length > 1) return null;
  if (!env.shape?.order) return base;
  const { index, count } = env.shape.order;
  const top = index >= count - 1;
  const bottom = index <= 0;
  if (move === undefined) return top && bottom ? 'z-order-boundary' : null;
  return (move === 'front' || move === 'forward' ? top : bottom) ? 'z-order-boundary' : null;
}

function arrangement(env: PptxCommandEnvironment): PresentationCommandArrangementState | null {
  return env.shape?.arrangement ?? null;
}

/** Writing, no review, and a selected shape. */
function objectGate(env: PptxCommandEnvironment): Gate {
  return writeGate(env) ?? reviewGate(env) ?? (arrangement(env) ? null : 'shape-required');
}

function alignGate(env: PptxCommandEnvironment, value: PptxAlignment | undefined, relative?: 'slide' | 'selection'): Gate {
  const base = objectGate(env);
  const shapes = arrangement(env);
  if (base || !shapes) return base;
  if (shapes.topLevelIds.length !== shapes.shapeIds.length) return 'unsupported-selection';
  const against = relative ?? (shapes.topLevelIds.length === 1 ? 'slide' : 'selection');
  return value?.startsWith('distribute') && against === 'selection' && shapes.topLevelIds.length < 3
    ? 'more-shapes-required' : null;
}

/** Formattable selected shapes for line formatting. */
function lineGate(env: PptxCommandEnvironment): Gate {
  const base = objectGate(env);
  return base ?? (arrangement(env)!.items.every((item) => item.formattable) ? null : 'unsupported-selection');
}

function zoomLabel(scale: PptxZoom, env: PptxCommandEnvironment): string {
  return scale === 'fit' ? env.translate('toolbar.fit') : `${Math.round(scale * 100)}%`;
}

function sameZoom(a: PptxZoom, b: PptxZoom): boolean {
  return a === 'fit' || b === 'fit' ? a === b : Math.abs(a - b) < 0.001;
}

function toolOptions(env: PptxCommandEnvironment): PptxCommandChoice<'tool'>[] {
  return [
    { args: { value: 'select' }, label: env.translate('commands.selectTool') },
    { args: { value: 'textBox' }, label: env.translate('toolbar.textBoxTool') },
    { args: { value: 'line' }, label: env.translate('toolbar.lineTool') },
    ...SHAPE_PRESETS.map((preset) => ({
      args: { value: `shape:${preset.geometry}` as PptxEditorTool },
      label: env.translate(preset.labelKey),
    })),
  ];
}

function evaluateProposal(
  id: 'proposalAccept' | 'proposalReject',
  env: PptxCommandEnvironment,
  args: PptxCommandArgs['proposalAccept'] | undefined
): Evaluation<'proposalAccept'> {
  const base = writeGate(env) ?? (env.proposals ? null : 'proposals-unavailable');
  if (base || !args) return { gate: base };
  const proposal = env.proposals!.pending.find((candidate) => candidate.id === args.proposalId);
  if (!proposal) return { gate: 'proposal-not-found' };
  if (id === 'proposalReject') return { gate: null };
  return { gate: proposal.stale && !args.force ? 'proposal-stale' : null };
}

function evaluate<K extends PptxCommandId>(
  id: K,
  args: PptxCommandArgs[K] | undefined,
  env: PptxCommandEnvironment
): Evaluation<K> {
  const current = text(env);
  const t = env.translate;
  const result = <V extends PptxCommandId>(evaluation: Evaluation<V>) =>
    evaluation as unknown as Evaluation<K>;
  switch (id) {
    case 'bold':
    case 'italic':
    case 'underline':
    case 'strikethrough':
      return {
        gate: textGate(env),
        active: current?.[id as 'bold' | 'italic' | 'underline' | 'strikethrough'] ?? false,
      };
    case 'fontFamily': {
      const families = env.fontFamilies;
      return result<'fontFamily'>({
        gate: textGate(env),
        value: current ? current.fontFamily : undefined,
        options: families.map((family) => ({ args: { family }, label: family })),
        active: args
          ? current?.fontFamily === (args as PptxCommandArgs['fontFamily']).family
          : undefined,
      });
    }
    case 'fontSize': {
      const sizeArgs = args as PptxCommandArgs['fontSize'] | undefined;
      return result<'fontSize'>({
        gate: textGate(env),
        value: current ? current.fontSize : undefined,
        options: env.fontSizes.map((points) => ({ args: { points }, label: String(points) })),
        active: sizeArgs ? current?.fontSize === sizeArgs.points : undefined,
      });
    }
    case 'fontSizeStep':
      return { gate: textGate(env) };
    case 'textColor':
      return result<'textColor'>({
        gate: textGate(env),
        value: current ? current.color : undefined,
      });
    case 'alignment': {
      const alignmentArgs = args as PptxCommandArgs['alignment'] | undefined;
      return result<'alignment'>({
        gate: textGate(env),
        value: current ? current.alignment : undefined,
        options: ALIGNMENTS.map((option) => ({
          args: { value: option.value },
          label: t(option.labelKey),
        })),
        active: alignmentArgs ? current?.alignment === alignmentArgs.value : undefined,
      });
    }
    case 'bulletList': {
      const list = current?.list;
      const bulletArgs = args as PptxCommandArgs['bulletList'] | undefined;
      const value = list?.kind === 'bullet' ? { char: list.char, font: list.font } : null;
      return result<'bulletList'>({
        gate: textGate(env),
        value: current ? value : undefined,
        options: [
          ...BULLET_STYLES.map(({ style, labelKey }) => ({ args: { bullet: style }, label: t(labelKey) })),
          { args: { bullet: null }, label: t('commands.listNone') },
        ],
        active: bulletArgs
          ? bulletArgs.bullet ? value !== null && sameBullet(value, bulletArgs.bullet) : list?.kind === 'none'
          : list === null ? 'mixed' : list?.kind === 'bullet',
      });
    }
    case 'numberedList': {
      const list = current?.list;
      const numberArgs = args as PptxCommandArgs['numberedList'] | undefined;
      const value = list?.kind === 'number' ? list.scheme : null;
      return result<'numberedList'>({
        gate: textGate(env),
        value: current ? value : undefined,
        options: [
          ...NUMBER_SCHEMES.map(({ scheme, label }) => ({ args: { scheme }, label })),
          { args: { scheme: null }, label: t('commands.listNone') },
        ],
        active: numberArgs
          ? numberArgs.scheme ? value === numberArgs.scheme : list?.kind === 'none'
          : list === null ? 'mixed' : list?.kind === 'number',
      });
    }
    case 'listLevel': {
      const direction = (args as PptxCommandArgs['listLevel'] | undefined)?.direction;
      const levels = current?.levels;
      const atTop = levels ? levels.min >= MAX_LIST_LEVEL : false;
      const atBottom = levels ? levels.max <= 0 : false;
      const boundary = direction === 'increase' ? atTop : direction === 'decrease' ? atBottom : atTop && atBottom;
      return result<'listLevel'>({
        gate: textGate(env) ?? (boundary ? 'list-level-boundary' : null),
        value: current ? levels && levels.min === levels.max ? levels.min : null : undefined,
      });
    }
    case 'lineSpacing': {
      const spacingArgs = args as PptxCommandArgs['lineSpacing'] | undefined;
      const value = current?.lineSpacing ?? null;
      return result<'lineSpacing'>({
        gate: textGate(env),
        value: current ? value : undefined,
        options: LINE_SPACINGS.map((multiple) => ({
          args: { value: { multiple } },
          label: multiple.toFixed(multiple === 1.15 ? 2 : 1),
        })),
        active: spacingArgs && current ? value !== null && sameSpacing(value, spacingArgs.value) : undefined,
      });
    }
    case 'spaceBefore':
    case 'spaceAfter': {
      const pointsArgs = args as PptxCommandArgs['spaceBefore'] | undefined;
      const value = current ? (id === 'spaceBefore' ? current.spaceBefore : current.spaceAfter) ?? null : undefined;
      return result<'spaceBefore'>({
        gate: textGate(env),
        value,
        options: PARAGRAPH_SPACINGS.map((points) => ({
          args: { points },
          label: t('commands.pointsValue', { points }),
        })),
        active: pointsArgs && value !== undefined ? value === pointsArgs.points : undefined,
      });
    }
    case 'highlight': {
      const highlight = current?.highlight;
      const highlightArgs = args as PptxCommandArgs['highlight'] | undefined;
      return result<'highlight'>({
        gate: textGate(env),
        value: current ? highlight && highlight !== 'none' ? highlight : null : undefined,
        active: highlightArgs && current
          ? highlightArgs.color === null ? highlight === 'none' : highlight?.toLowerCase() === highlightArgs.color.toLowerCase()
          : highlight === null ? 'mixed' : highlight !== undefined && highlight !== 'none',
      });
    }
    case 'link': {
      const link = current?.link ?? null;
      const target = (args as PptxCommandArgs['link'] | undefined)?.target;
      const gate = textGate(env) ?? (current?.kind === 'caret' && link === null ? 'range-required' : null);
      return result<'link'>({
        gate,
        value: current ? link && link !== 'mixed' ? link : null : undefined,
        active: target
          ? link !== null && link !== 'mixed' && sameLink(link, target)
          : link === 'mixed' ? 'mixed' : link !== null,
      });
    }
    case 'insertSlide': {
      const slideArgs = args as PptxCommandArgs['insertSlide'] | undefined;
      const layout = slideArgs?.layoutPartPath;
      const known =
        typeof layout !== 'string' ||
        env.layouts.some((option) => option.args.layoutPartPath === layout);
      return result<'insertSlide'>({
        gate: writeGate(env) ?? (known ? null : 'invalid-layout'),
        value: env.slide ? env.slide.layoutPartPath : undefined,
        options: env.layouts,
        active:
          slideArgs && layout !== undefined && env.slide
            ? (layout ?? null) === env.slide.layoutPartPath
            : undefined,
      });
    }
    case 'insertImage':
      return { gate: writeGate(env) ?? slideGate(env) ?? reviewGate(env) };
    case 'tool': {
      const tool = (args as PptxCommandArgs['tool'] | undefined)?.value;
      const gate = tool === 'select' ? documentGate(env) : writeGate(env) ?? slideGate(env);
      return result<'tool'>({
        gate,
        value: env.tool,
        options: toolOptions(env),
        active: tool ? env.tool === tool : undefined,
      });
    }
    case 'shapeFill':
      return result<'shapeFill'>({
        gate: shapeGate(env),
        value: env.shape?.formattable ? env.shape.fill : undefined,
      });
    case 'shapeStrokeColor':
      return result<'shapeStrokeColor'>({
        gate: shapeGate(env),
        value: env.shape?.formattable ? env.shape.stroke : undefined,
      });
    case 'shapeStrokeWidth': {
      const widthArgs = args as PptxCommandArgs['shapeStrokeWidth'] | undefined;
      const value = env.shape?.formattable ? env.shape.strokeWidth : undefined;
      return result<'shapeStrokeWidth'>({
        gate: shapeGate(env),
        value,
        options: [
          { args: { points: null }, label: t('toolbar.noBorder') },
          ...STROKE_WIDTHS.map((width) => ({
            args: { points: width },
            label: t('toolbar.borderWidthValue', { width }),
          })),
        ],
        active: widthArgs && value !== undefined ? value === widthArgs.points : undefined,
      });
    }
    case 'shapeAdjustment': {
      const shape = env.shape?.formattable ? env.shape : null;
      const primary = shape ? primaryAdjustment(shape.adjustments as Record<string, number>) : null;
      const adjustmentArgs = args as PptxCommandArgs['shapeAdjustment'] | undefined;
      const gate = shapeGate(env) ?? (primary ? null : 'invalid-adjustment');
      const limit = primary ? adjustmentLimit(shape!.geometry, primary[0]) : 1;
      const invalid =
        adjustmentArgs &&
        shape &&
        (!Object.prototype.hasOwnProperty.call(shape.adjustments, adjustmentArgs.name) ||
          adjustmentArgs.value < 0 ||
          adjustmentArgs.value > adjustmentLimit(shape.geometry, adjustmentArgs.name));
      const steps = primary
        ? Array.from({ length: Math.round(limit * 10) + 1 }, (_, index) => index / 10)
        : [];
      return result<'shapeAdjustment'>({
        gate: gate ?? (invalid ? 'invalid-adjustment' : null),
        value: shape ? (primary ? { name: primary[0], value: primary[1] } : null) : undefined,
        options: primary
          ? steps.map((value) => ({
              args: { name: primary[0], value },
              label: `${Math.round(value * 100)}%`,
            }))
          : [],
        active:
          adjustmentArgs && primary
            ? adjustmentArgs.name === primary[0] &&
              Math.abs(adjustmentArgs.value - primary[1]) < 0.0005
            : undefined,
      });
    }
    case 'zOrder':
      return {
        gate: zOrderGate(env, (args as PptxCommandArgs['zOrder'] | undefined)?.value),
        reasonKey: env.shape ? undefined : 'commands.reasons.objectRequired',
      };
    case 'rotate': {
      const shapes = arrangement(env);
      const rotateArgs = args as PptxCommandArgs['rotate'] | undefined;
      return result<'rotate'>({
        gate: objectGate(env) ?? (shapes?.canTransform === false ? 'unsupported-selection' : null),
        value: shapes ? shapes.rotation : undefined,
        options: [
          { args: { by: 90 }, label: t('toolbar.rotateRight') },
          { args: { by: -90 }, label: t('toolbar.rotateLeft') },
        ],
        active: rotateArgs && 'to' in rotateArgs && shapes ? shapes.rotation === normalizedDegrees(rotateArgs.to) : undefined,
      });
    }
    case 'flip': {
      const shapes = arrangement(env);
      const axis = (args as PptxCommandArgs['flip'] | undefined)?.axis;
      const flipped = axis === 'horizontal' ? shapes?.flipH : axis === 'vertical' ? shapes?.flipV : undefined;
      return result<'flip'>({
        gate: objectGate(env) ?? (shapes?.canTransform === false ? 'unsupported-selection' : null),
        value: shapes ? { horizontal: shapes.flipH, vertical: shapes.flipV } : undefined,
        options: [
          { args: { axis: 'horizontal' }, label: t('toolbar.flipHorizontal') },
          { args: { axis: 'vertical' }, label: t('toolbar.flipVertical') },
        ],
        active: flipped === undefined ? undefined : flipped === null ? 'mixed' : flipped,
      });
    }
    case 'align': {
      const alignArgs = args as PptxCommandArgs['align'] | undefined;
      const gate = alignGate(env, alignArgs?.value, alignArgs?.relative);
      const several = (arrangement(env)?.shapeIds.length ?? 0) > 1;
      return result<'align'>({
        gate,
        options: [
          ...OBJECT_ALIGNMENTS.map((entry) => ({ args: { value: entry.value }, label: t(entry.labelKey) })),
          ...several ? OBJECT_ALIGNMENTS.map((entry) => ({ args: { value: entry.value, relative: 'slide' as const },
            label: t('toolbar.alignToSlide', { label: t(entry.labelKey) }) })) : [],
        ],
        reasonKey: gate === 'shape-required' ? 'commands.reasons.objectRequired' : undefined,
      });
    }
    case 'group': {
      const shapes = arrangement(env);
      const base = objectGate(env);
      const mixed = shapes && shapes.topLevelIds.length !== shapes.shapeIds.length;
      return {
        gate: base ?? (mixed ? 'unsupported-selection' : shapes!.canGroup ? null
          : shapes!.topLevelIds.length < 2 ? 'more-shapes-required' : 'unsupported-selection'),
      };
    }
    case 'ungroup': {
      const shapes = arrangement(env);
      return { gate: objectGate(env) ?? (shapes!.canUngroup ? null : 'group-required') };
    }
    case 'duplicate': {
      const shapes = arrangement(env);
      const gate = objectGate(env) ?? (shapes!.topLevelIds.length === shapes!.shapeIds.length ? null : 'unsupported-selection');
      return { gate, reasonKey: gate === 'shape-required' ? 'commands.reasons.objectRequired' : undefined };
    }
    case 'shapeGeometry': {
      const shapes = arrangement(env);
      const points = (value: number | null | undefined) => value == null ? null : Math.round(value / EMU_PER_POINT * 100) / 100;
      return result<'shapeGeometry'>({
        gate: objectGate(env) ?? (shapes?.canTransform === false ? 'unsupported-selection' : null),
        value: shapes ? { x: points(shapes.x), y: points(shapes.y), width: points(shapes.width), height: points(shapes.height),
          rotation: shapes.rotation, lockAspect: shapes.lockAspect } : undefined,
      });
    }
    case 'shapeStrokeDash': {
      const shapes = arrangement(env);
      const dash = (args as PptxCommandArgs['shapeStrokeDash'] | undefined)?.dash;
      return result<'shapeStrokeDash'>({
        gate: lineGate(env),
        value: shapes ? shapes.dash as LineDash | null : undefined,
        options: LINE_DASHES.map((entry) => ({ args: { dash: entry.dash }, label: t(entry.labelKey) })),
        active: dash && shapes ? shapes.dash === dash : undefined,
      });
    }
    case 'shapeArrows': {
      const shapes = arrangement(env);
      const ends = (args as PptxCommandArgs['shapeArrows'] | undefined)?.value;
      const value = shapes && shapes.headEnd !== null && shapes.tailEnd !== null
        ? { start: shapes.headEnd as LineEndType, end: shapes.tailEnd as LineEndType } : null;
      return result<'shapeArrows'>({
        gate: lineGate(env),
        value: shapes ? value : undefined,
        options: LINE_ARROWS.map((entry) => ({ args: { value: entry.value }, label: t(entry.labelKey) })),
        active: ends && shapes ? value?.start === ends.start && value?.end === ends.end : undefined,
      });
    }
    case 'save':
      return { gate: documentGate(env) };
    case 'exportPng':
    case 'slideshow':
      return { gate: documentGate(env) ?? slideGate(env) };
    case 'undo':
      return {
        gate: writeGate(env) ?? (env.canUndo || env.pendingInput ? null : 'nothing-to-undo'),
      };
    case 'redo':
      return {
        gate: writeGate(env) ?? (env.canRedo || env.pendingInput ? null : 'nothing-to-redo'),
      };
    case 'zoom': {
      const zoomArgs = args as PptxCommandArgs['zoom'] | undefined;
      const levels: PptxZoom[] = ['fit', ...ZOOM_LEVELS];
      return result<'zoom'>({
        gate: documentGate(env),
        value: env.zoom,
        options: levels.map((scale) => ({ args: { scale }, label: zoomLabel(scale, env) })),
        active: zoomArgs ? sameZoom(env.zoom, zoomArgs.scale) : undefined,
      });
    }
    case 'proposalsPanel': {
      const panelArgs = args as PptxCommandArgs['proposalsPanel'] | undefined;
      const open = env.proposals?.open ?? false;
      return result<'proposalsPanel'>({
        gate: writeGate(env) ?? (env.proposals ? null : 'proposals-unavailable'),
        value: open,
        active: panelArgs ? open === panelArgs.open : open,
      });
    }
    case 'proposalSelect': {
      const selectArgs = args as PptxCommandArgs['proposalSelect'] | undefined;
      const canvas = env.proposals?.canvas;
      const base = writeGate(env) ?? (canvas ? null : 'proposals-unavailable');
      const known =
        !selectArgs ||
        !canvas ||
        canvas.available.some((proposal) => proposal.id === selectArgs.proposalId);
      return result<'proposalSelect'>({
        gate:
          base ??
          (canvas && canvas.available.length === 0 ? 'proposal-not-found' : null) ??
          (known ? null : 'proposal-not-found'),
        value: canvas?.selectedId ?? null,
        options: (canvas?.available ?? []).map((proposal) => ({
          args: { proposalId: proposal.id },
          label: proposal.label,
        })),
        active: selectArgs ? canvas?.selectedId === selectArgs.proposalId : undefined,
      });
    }
    case 'proposalDiff': {
      const diffArgs = args as PptxCommandArgs['proposalDiff'] | undefined;
      const canvas = env.proposals?.canvas;
      return result<'proposalDiff'>({
        gate:
          writeGate(env) ??
          (canvas ? null : 'proposals-unavailable') ??
          (canvas?.selectedId ? null : 'proposal-not-found'),
        value: canvas?.diff ?? false,
        active: diffArgs ? (canvas?.diff ?? false) === diffArgs.enabled : canvas?.diff ?? false,
      });
    }
    case 'proposalAccept':
    case 'proposalReject':
      return result(
        evaluateProposal(id, env, args as PptxCommandArgs['proposalAccept'] | undefined)
      );
    case 'slideLayout':
    case 'slideBackground':
    case 'hideSlide':
    case 'addSection':
    case 'renameSection':
    case 'removeSection':
    case 'moveSection':
    case 'slideSize':
      return { gate: writeGate(env) ?? reviewGate(env) ?? 'unsupported-command' };
    case 'editMaster':
      return { gate: documentGate(env) ?? 'unsupported-command' };
    case 'slideTransition':
    case 'addAnimation':
    case 'animation':
    case 'removeAnimation':
    case 'moveAnimation':
      return { gate: writeGate(env) ?? reviewGate(env) ?? 'unsupported-command' };
    default:
      return { gate: 'unsupported-command' };
  }
}

function choiceState<K extends PptxCommandId>(
  state: PptxCommandState<K>
): PptxCommandOption<K>['state'] {
  const active = state.active === undefined ? {} : { active: state.active };
  return state.enabled
    ? { ...active, enabled: true }
    : { ...active, enabled: false, disabledReason: state.disabledReason };
}

/** The editor's gate for a contributed command; null when it passes. */
export function contributedCommandGate(
  mutatesDocument: boolean,
  env: PptxCommandEnvironment | null
): CommandReason<PptxCommandDisabledCode> | null {
  if (!env) return commandReason('editor-unavailable', null);
  const gate = mutatesDocument ? writeGate(env) : documentGate(env);
  return gate ? commandReason(gate, env) : null;
}

/** The single availability gate for snapshots and execution. */
export function evaluatePptxCommand<K extends PptxCommandId>(
  id: K,
  args: PptxCommandArgs[K] | undefined,
  env: PptxCommandEnvironment | null
): PptxCommandState<K> {
  if (!env) {
    return { enabled: false, disabledReason: commandReason('editor-unavailable', null) };
  }
  const evaluation: Evaluation<K> = (env.gates?.(id, args, env) as Evaluation<K> | undefined) ??
    (validArgs(id, args) ? evaluate(id, args, env) : { gate: documentGate(env) ?? 'invalid-arguments' });
  const gate = env.hostDisabled?.(id) ? 'host-disabled' : evaluation.gate;
  const presentation: {
    active?: boolean | 'mixed';
    value?: PptxCommandValues[K];
    options?: readonly PptxCommandOption<K>[];
  } = {};
  if (evaluation.active !== undefined) presentation.active = evaluation.active;
  if (evaluation.value !== undefined) presentation.value = evaluation.value;
  if (evaluation.options !== undefined && args === undefined) {
    presentation.options = evaluation.options.map((option) => ({
      ...option,
      state: choiceState(evaluatePptxCommand(id, option.args, env)),
    }));
  }
  return gate
    ? {
        ...presentation,
        enabled: false,
        disabledReason: commandReason(
          gate,
          env,
          gate === evaluation.gate ? evaluation.reasonKey : undefined
        ),
      }
    : { ...presentation, enabled: true };
}
