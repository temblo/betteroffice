import type {
  AnimationDirection, AnimationEffectName, AnimationPatch, AnimationTrigger, ArrangeMode, ChartDataRefusal, ChartTable,
  ChartWorkbook, HyperlinkTarget, MediaOptionsPatch, ThemeColorSlot, ThemeDefinition, ThemeFontSlot,
  LineDash, LineEndType, ParagraphAlignment, PptxEditRefusal, PptxTextQuery, PptxTextQueryMatch, SlideTransitionPatch,
  TableAxis, TableBorderEdges,
} from '@betteroffice/pptx';
import type { PptxCommentAuthor } from './reviewGates';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import type { CommandReason, CommandState } from '../../../../shared/host-contracts/commands';
import type { PluginCommandResult } from '../../../../shared/host-contracts/plugins';
import type { PptxEditorTool, PptxZoom } from '../components/toolbarTypes';

export type {
  CommandReason,
  CommandState,
  JsonValue,
} from '../../../../shared/host-contracts/commands';

/**
 * A paint-order move of the selected object among its siblings.
 * @experimental
 */
export type PptxZOrderMove = 'front' | 'forward' | 'backward' | 'back';

/**
 * A list marker character and the typeface it is drawn in; `null` follows the text's font.
 * @experimental
 */
export type PptxBulletStyle = {
  char: string;
  font: string | null;
};

/**
 * An `a:buAutoNum` scheme, such as `arabicPeriod` (1.) or `alphaLcParenR` (a)).
 * @experimental
 */
export type PptxNumberScheme = string;

/**
 * Line spacing as a multiple of single spacing, or exactly so many points.
 * @experimental
 */
export type PptxLineSpacing = { multiple: number } | { points: number };

/**
 * Where selected shapes line up: an edge or center, or even gaps between three or more.
 * @experimental
 */
export type PptxAlignment = ArrangeMode;

/**
 * The selection's geometry in points and degrees, as a Format panel shows it.
 * @experimental
 */
export type PptxShapeGeometry = {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
  lockAspect: boolean;
};

/**
 * The selection's geometry; a `null` field differs across the selected shapes.
 * @experimental
 */
export type PptxShapeGeometryValue = { [K in keyof PptxShapeGeometry]: PptxShapeGeometry[K] | null };

/**
 * The ends of a line; `none` draws no arrow.
 * @experimental
 */
export type PptxLineEnds = {
  start: LineEndType;
  end: LineEndType;
};

/**
 * A table's style flags: header and total rows, first and last columns, banded rows and columns.
 * @experimental
 */
export type PptxTableStyleFlags = {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  bandRow: boolean;
  bandCol: boolean;
};

/**
 * The fractions of a picture's image a crop cuts away at each edge, each from 0, leaving at least 1%.
 * @experimental
 */
export type PptxPictureCrop = {
  left: number;
  top: number;
  right: number;
  bottom: number;
};

/**
 * A selected media shape's kind and how the slideshow plays it.
 * @experimental
 */
export type PptxMediaValue = {
  kind: 'video' | 'audio';
  play: 'onClick' | 'auto';
  loop: boolean;
  hideWhenStopped: boolean;
  volume: number;
  muted: boolean;
  trimStartMs: number;
  trimEndMs: number;
};

/**
 * A selected chart's workbook and the reason its data cannot be edited, `null` when it can.
 * @experimental
 */
export type PptxChartDataValue = {
  workbook: ChartWorkbook;
  refusal: ChartDataRefusal | null;
};

/**
 * A shape's alternative text.
 * @experimental
 */
export type PptxAltText = {
  title: string;
  description: string;
  decorative: boolean;
};

/**
 * A slide size preset: `widescreen` 16:9, `standard` 4:3, `wide` 16:10 or `a4`; or a custom size in points.
 * @experimental
 */
export type PptxSlideSize = 'widescreen' | 'standard' | 'wide' | 'a4' | { widthPt: number; heightPt: number };

/**
 * A background for slides: a color, a two-color linear gradient, an image stretched over the slide, or
 * the layout's.
 * @experimental
 */
export type PptxSlideBackground =
  | { kind: 'color'; color: string }
  | { kind: 'gradient'; from: string; to: string; angle?: number }
  | { kind: 'picture'; contentType: string; bytes: ArrayBuffer }
  | { kind: 'inherit' };

/**
 * A slide's transition as a control shows it: kind `none` without one.
 * @experimental
 */
export type PptxTransitionValue = {
  kind: string;
  direction?: string;
  throughBlack?: boolean;
  durationMs: number;
  advanceOnClick: boolean;
  advanceAfterMs?: number;
};

/**
 * An effect of a slide's sequence as a control shows it.
 * @experimental
 */
export type PptxAnimationValue = {
  id: string;
  shapeId: string | null;
  class: string;
  effect?: string;
  direction?: string;
  amount?: number;
  trigger: string;
  delayMs: number;
  durationMs: number;
  byParagraph?: boolean;
  paragraphs?: [number, number];
};

/**
 * The selected slides' background as a control shows it.
 * @experimental
 */
export type PptxSlideBackgroundValue =
  | { kind: 'color'; color: string | null }
  | { kind: 'gradient' }
  | { kind: 'picture' }
  | { kind: 'inherit' };

/**
 * Arguments of every PPTX editor command, keyed by command id.
 * @experimental
 */
export interface PptxCommandArgs {
  cut: null;
  copy: null;
  paste: null;
  /** Pastes the clipboard's text without formatting. */
  pasteAsPlainText: null;
  deleteObject: null;
  deleteSlide: null;
  duplicateSlide: null;
  tableInsert: { kind: 'row' | 'column'; position: 'before' | 'after' };
  tableDelete: { kind: 'row' | 'column' | 'table' };
  /** Adds a table of `rows` by `columns` cells, 1 to 75 each, centered on the slide, and selects it. */
  insertTable: { rows: number; columns: number };
  /** `#rrggbb` on the selected cells; `null` gives them no fill. */
  tableCellFill: { color: string | null };
  /** Draws `edges` of the selected cells in `color`, black by default, `widthPt` wide, 1 by default; `none` clears them. */
  tableBorders: { edges: TableBorderEdges; color?: string; widthPt?: number };
  /** Merges the selected cells into their first one, moving their text there. */
  mergeCells: null;
  /** Splits the merged cell holding the caret back into its cells. */
  splitCell: null;
  /** Gives the selected cells' rows or columns, or the whole table's without a cell selection, the same size. */
  tableDistribute: { axis: TableAxis };
  /** Turns the named table style options on or off. */
  tableStyleOptions: Partial<PptxTableStyleFlags>;
  /** `null` crops on the canvas with handles at the picture's edges; fractions of the image to cut away crop at once. */
  cropPicture: { crop: PptxPictureCrop } | null;
  /** `null` picks an image file; an image's bytes replace the selected picture's image at once, in its frame. */
  replaceImage: { contentType: string; bytes: ArrayBuffer } | null;
  /** Shows the whole image again; `size` also gives the picture its own size. */
  resetPicture: { size: boolean };
  /** Sets the selected shape's alternative text; absent fields stay and an empty string clears one. */
  altText: Partial<PptxAltText>;
  /** Replaces the selected chart's data as one change; `api.chartData` reads the table to start from. */
  chartData: { table: ChartTable };
  /**
   * Inserts a video or audio file on the current slide as a picture that plays it, with `poster`
   * or a neutral poster frame; the inserted shape is selected. One change.
   */
  insertMedia: {
    contentType: string;
    bytes: ArrayBuffer;
    poster?: { contentType: string; bytes: ArrayBuffer };
    options?: MediaOptionsPatch;
    durationMs?: number;
    name?: string;
  };
  /** Changes how the slideshow plays the selected video or audio. */
  mediaOptions: MediaOptionsPatch;
  /** Gives every master a built-in theme by id, or `theme` in full: colours, fonts and name. One change. */
  theme: { builtin: string; theme?: never } | { theme: ThemeDefinition; builtin?: never };
  /** Sets one colour of the deck's theme. */
  themeColor: { slot: ThemeColorSlot; color: string };
  /** Sets the theme's heading (`major`) or body (`minor`) typeface. */
  themeFont: { slot: ThemeFontSlot; typeface: string };
  /** Puts the slides, the selected ones by default, on a layout of their master, placeholders mapped onto its own. */
  slideLayout: { layoutPartPath: string; slideIds?: readonly string[] };
  /** Sets the background of the slides, the selected ones by default, or of every slide with `all`. One change. */
  slideBackground: { background: PptxSlideBackground; slideIds?: readonly string[]; all?: boolean };
  /** Hides the slides, the selected ones by default, from the slideshow, or shows them; `null` toggles. */
  hideSlide: { hidden: boolean; slideIds?: readonly string[] } | null;
  /** Starts a section at a slide, the first selected one by default; a deck without sections puts the slides before it in a first one. */
  addSection: { name?: string; slideId?: string };
  /** Renames a section, the first selected slide's by default. */
  renameSection: { name: string; sectionId?: string };
  /** Removes a section, the first selected slide's by default, keeping its slides. */
  removeSection: { sectionId?: string };
  /** Moves a section and its slides, the first selected slide's by default, so it becomes section `index`. */
  moveSection: { index: number; sectionId?: string };
  /** Resizes the slides; `scale`, the default, scales what slides, layouts and masters hold to fit. */
  slideSize: { size: PptxSlideSize; mode?: 'scale' | 'keep' };
  /** Shows the masters and layouts in place of the slides to edit them, or the slides again; `null` toggles. */
  editMaster: { enabled: boolean } | null;
  /**
   * Changes the transition of the slides, the selected ones by default, or of every slide with
   * `all`: each field given replaces that field. One change.
   */
  slideTransition: { transition: SlideTransitionPatch; slideIds?: readonly string[]; all?: boolean };
  /**
   * Adds an effect to the shapes selected at the top of the current slide, or to `shapeId`, last
   * in its sequence. One change; the new effect becomes the selected one.
   */
  addAnimation: {
    class: 'entrance' | 'exit' | 'emphasis';
    effect: AnimationEffectName;
    direction?: AnimationDirection;
    amount?: number;
    trigger?: AnimationTrigger;
    delayMs?: number;
    durationMs?: number;
    byParagraph?: boolean;
    shapeId?: string;
  };
  /**
   * Changes an effect's settings: the one `animationId` names, the selected one (`selectAnimation`),
   * or the selected shape's first. Each field given replaces that setting.
   */
  animation: AnimationPatch & { animationId?: string };
  /** Removes an effect, the selected one by default; without one, every effect of the selected shapes. */
  removeAnimation: { animationId?: string } | null;
  /** Moves an effect, the selected one by default, to `index` of the slide's sequence, or one place with `by`. */
  moveAnimation: { animationId?: string; index?: number; by?: -1 | 1 };
  bold: null;
  italic: null;
  underline: null;
  strikethrough: null;
  fontFamily: { family: string };
  /** Size in points, 1 to 400. */
  fontSize: { points: number };
  fontSizeStep: { direction: 'increase' | 'decrease' };
  /** `#rrggbb`. */
  textColor: { color: string };
  alignment: { value: ParagraphAlignment };
  /** `null` toggles bullets; `{ bullet: null }` removes the list marker. */
  bulletList: { bullet: PptxBulletStyle | null } | null;
  /** `null` toggles numbering; `{ scheme: null }` removes the list marker. */
  numberedList: { scheme: PptxNumberScheme | null; startAt?: number } | null;
  /** Moves each selected paragraph one list level, within 0 to 8. */
  listLevel: { direction: 'increase' | 'decrease' };
  lineSpacing: { value: PptxLineSpacing };
  /** Points, 0 to 1584. */
  spaceBefore: { points: number };
  /** Points, 0 to 1584. */
  spaceAfter: { points: number };
  /** `#rrggbb`; `null` removes the highlight. */
  highlight: { color: string | null };
  /** Links the selected text, or at a caret the link around it; `null` removes the link. */
  link: { target: HyperlinkTarget | null };
  /** Omit the layout to reuse the current slide's; `null` inserts without one. */
  insertSlide: { layoutPartPath?: string | null };
  insertImage: null;
  /** Selects, or arms text-box or `shape:<preset>` placement on the canvas. */
  tool: { value: PptxEditorTool };
  /** `#rrggbb`; `null` removes the fill. */
  shapeFill: { color: string | null };
  /** `#rrggbb`; `null` removes the outline. */
  shapeStrokeColor: { color: string | null };
  /** Outline width in points; `null` removes the outline. */
  shapeStrokeWidth: { points: number | null };
  /** An adjustment of the selected shape, as a fraction of its range. */
  shapeAdjustment: { name: string; value: number };
  zOrder: { value: PptxZOrderMove };
  /** Turns each selected shape by `by` degrees clockwise, or to `to` degrees. */
  rotate: { by: number } | { to: number };
  /** Flips each selected shape in place. */
  flip: { axis: 'horizontal' | 'vertical' };
  /** Against the slide for one shape, the selection's box for several; distributing needs three. */
  /** `relative` aligns several shapes to the slide instead of their own box. */
  align: { value: PptxAlignment; relative?: 'slide' | 'selection' };
  /** Groups the selected shapes, two or more at the top of the slide. */
  group: null;
  /** Ungroups the selected groups. */
  ungroup: null;
  /** Sets any of the selection's position and size in points, rotation in degrees and aspect lock. */
  shapeGeometry: Partial<PptxShapeGeometry>;
  /** Copies the selected shapes, slightly offset, and selects the copies. */
  duplicate: null;
  shapeStrokeDash: { dash: LineDash };
  shapeArrows: { value: PptxLineEnds };
  save: null;
  exportPng: null;
  slideshow: null;
  undo: null;
  redo: null;
  /** 1 is 100%, from 0.1 to 5; `'fit'` fits the slide to the window. */
  zoom: { scale: number | 'fit' };
  /** `null` toggles the panel. */
  proposalsPanel: { open: boolean } | null;
  proposalSelect: { proposalId: string };
  /** Shows the selected proposal's changes on the canvas, or the editable slide. */
  proposalDiff: { enabled: boolean };
  /** `force` applies a proposal whose targets changed after it was made. */
  proposalAccept: { proposalId: string; force?: boolean };
  proposalReject: { proposalId: string };
  /**
   * Adds a comment on `shapeId`, at `point` of the current slide in EMU, or on the leading selected
   * shape, written as `author` or the editor's `commentAuthor`. One change; the new thread becomes
   * the selected one. A deck without comments takes modern threads, which can be resolved.
   */
  addComment: { text: string; shapeId?: string; point?: { xEmu: number; yEmu: number }; author?: PptxCommentAuthor };
  /** Replies to the thread `commentId` names or holds, or to the selected one. */
  replyComment: { text: string; commentId?: string; author?: PptxCommentAuthor };
  /**
   * Replaces the text of a comment or reply the editor's `commentAuthor` wrote, the same name and
   * initials; the worker refuses an edit by anyone else.
   */
  editComment: { commentId: string; text: string };
  /** Resolves a thread, the selected one by default, or reopens it with `resolved: false`. */
  resolveComment: { resolved: boolean; commentId?: string };
  /**
   * Deletes a comment with its replies, or one reply; the selected one by default. Anyone can
   * delete any comment, as in PowerPoint.
   */
  deleteComment: { commentId?: string } | null;
  /**
   * Replaces one match `api.findAll` returned, while it still reads the same; refused with
   * `match-not-replaceable` for a match inside a field. One change.
   */
  replaceText: { match: PptxTextQueryMatch; replacement: string };
  /**
   * Replaces every match of `query` a replacement can change, in slides, tables and notes; one
   * change and one undo step. An empty replacement deletes them. Ignores case unless
   * `query.matchCase` is true, as `api.findAll` does.
   */
  replaceAll: { query: PptxTextQuery; replacement: string };
}

/** @experimental */
export type PptxCommandId = keyof PptxCommandArgs;

/**
 * Commands presented as a choice between options.
 * @experimental
 */
export type PptxSelectCommandId =
  | 'fontFamily'
  | 'fontSize'
  | 'alignment'
  | 'insertTable'
  | 'tableBorders'
  | 'tableDistribute'
  | 'tableStyleOptions'
  | 'resetPicture'
  | 'slideLayout'
  | 'slideBackground'
  | 'slideSize'
  | 'slideTransition'
  | 'addAnimation'
  | 'animation'
  | 'bulletList'
  | 'numberedList'
  | 'lineSpacing'
  | 'spaceBefore'
  | 'spaceAfter'
  | 'highlight'
  | 'insertSlide'
  | 'tool'
  | 'shapeStrokeWidth'
  | 'shapeAdjustment'
  | 'rotate'
  | 'flip'
  | 'align'
  | 'shapeStrokeDash'
  | 'shapeArrows'
  | 'zoom'
  | 'proposalSelect';

/**
 * Current values reported in {@link PptxCommandState.value}, keyed by command id.
 * @experimental
 */
export interface PptxCommandValues {
  cut: null;
  copy: null;
  paste: null;
  pasteAsPlainText: null;
  deleteObject: null;
  deleteSlide: null;
  duplicateSlide: null;
  tableInsert: null;
  tableDelete: null;
  insertTable: null;
  /** `#rrggbb` when the selected cells share a solid fill; `null` without one, and `active` is `mixed` when they differ. */
  tableCellFill: string | null;
  tableBorders: null;
  mergeCells: null;
  splitCell: null;
  tableDistribute: null;
  /** The table's style flags. */
  tableStyleOptions: PptxTableStyleFlags | null;
  /** The fractions of the selected picture's image its crop cuts away. */
  cropPicture: PptxPictureCrop | null;
  replaceImage: null;
  resetPicture: null;
  /** The selected shape's alternative text. */
  altText: PptxAltText | null;
  /** Where the selected chart's data lives and why it cannot be edited, if it cannot. */
  chartData: PptxChartDataValue | null;
  insertMedia: null;
  /** The selected media shape's kind and playback. */
  mediaOptions: PptxMediaValue | null;
  /** The deck's theme; the options are the built-in themes. */
  theme: ThemeDefinition | null;
  /** The deck theme's colours by slot. */
  themeColor: Record<ThemeColorSlot, string> | null;
  /** The deck theme's heading and body typefaces. */
  themeFont: { major: string; minor: string } | null;
  /** The layout part of the selected slides; `null` when they differ. */
  slideLayout: string | null;
  /** The selected slides' background; `null` when they differ. */
  slideBackground: PptxSlideBackgroundValue | null;
  /** Whether the selected slides are hidden; `active` is `mixed` when they differ. */
  hideSlide: boolean | null;
  addSection: null;
  /** The first selected slide's section name. */
  renameSection: string | null;
  removeSection: null;
  /** The first selected slide's section's place among the sections. */
  moveSection: number | null;
  /** The slide size: a preset it matches, or its size in points. */
  slideSize: PptxSlideSize;
  /** Whether the masters and layouts are shown. */
  editMaster: boolean;
  /** The targeted slides' transition, kind `none` without one; `null` when they differ. */
  slideTransition: PptxTransitionValue | null;
  addAnimation: null;
  /** The effect the command acts on. */
  animation: PptxAnimationValue | null;
  removeAnimation: null;
  /** The place of the effect the command acts on in the slide's sequence. */
  moveAnimation: number | null;
  bold: null;
  italic: null;
  underline: null;
  strikethrough: null;
  /** `null` when the selection mixes families. */
  fontFamily: string | null;
  /** Points; `null` when the selection mixes sizes. */
  fontSize: number | null;
  fontSizeStep: null;
  /** `#rrggbb`; `null` when the selection mixes colors. */
  textColor: string | null;
  /** `null` when the selected paragraphs differ. */
  alignment: ParagraphAlignment | null;
  /** The bullet when every selected paragraph has the same one; `active` says whether they are bulleted. */
  bulletList: PptxBulletStyle | null;
  /** The scheme when every selected paragraph is numbered alike; `active` says whether they are numbered. */
  numberedList: PptxNumberScheme | null;
  /** The list level when every selected paragraph shares it. */
  listLevel: number | null;
  /** `null` when the selected paragraphs differ. */
  lineSpacing: PptxLineSpacing | null;
  /** Points; `null` when the selected paragraphs differ or use a percentage. */
  spaceBefore: number | null;
  /** Points; `null` when the selected paragraphs differ or use a percentage. */
  spaceAfter: number | null;
  /** `#rrggbb` when the selected text has one highlight; `active` is `mixed` when it varies. */
  highlight: string | null;
  /** The link of the selected text, the file's included, when it has one; `active` is `mixed` when it varies. */
  link: HyperlinkTarget | null;
  /** The current slide's layout part. */
  insertSlide: string | null;
  insertImage: null;
  tool: PptxEditorTool;
  /** `#rrggbb`; `null` without a fill. */
  shapeFill: string | null;
  /** `#rrggbb`; `null` without an outline. */
  shapeStrokeColor: string | null;
  /** Points; `null` without an outline. */
  shapeStrokeWidth: number | null;
  /** The shape's primary adjustment; `null` when it has none. */
  shapeAdjustment: { name: string; value: number } | null;
  zOrder: null;
  /** Degrees; `null` when the selected shapes differ. */
  rotate: number | null;
  /** Whether the selected shapes are flipped; `null` per axis when they differ. */
  flip: { horizontal: boolean | null; vertical: boolean | null };
  align: null;
  group: null;
  ungroup: null;
  shapeGeometry: PptxShapeGeometryValue;
  duplicate: null;
  /** `null` when the selected shapes differ. */
  shapeStrokeDash: LineDash | null;
  /** `null` when the selected shapes differ. */
  shapeArrows: PptxLineEnds | null;
  save: null;
  exportPng: null;
  slideshow: null;
  undo: null;
  redo: null;
  zoom: PptxZoom;
  /** Whether the proposals panel is open. */
  proposalsPanel: boolean;
  /** The proposal shown on the canvas. */
  proposalSelect: string | null;
  /** Whether the canvas shows the selected proposal's changes. */
  proposalDiff: boolean;
  proposalAccept: null;
  proposalReject: null;
  addComment: null;
  replyComment: null;
  editComment: null;
  /** Whether the thread the command acts on is resolved. */
  resolveComment: boolean | null;
  deleteComment: null;
  replaceText: null;
  replaceAll: null;
}

/**
 * Why a command is unavailable.
 * @experimental
 */
export type PptxCommandDisabledCode =
  | 'clipboard-unavailable'
  | 'table-required'
  | 'last-slide'
  | 'editor-unavailable'
  | 'document-loading'
  | 'no-document'
  | 'read-only'
  | 'nothing-to-undo'
  | 'nothing-to-redo'
  | 'text-selection-required'
  | 'shape-required'
  | 'slide-required'
  | 'unsupported-selection'
  | 'invalid-layout'
  | 'invalid-adjustment'
  | 'z-order-boundary'
  /** The selected paragraphs are already at the first or last list level. */
  | 'list-level-boundary'
  /** A link needs selected text, or a caret inside a link. */
  | 'range-required'
  /** Grouping needs two shapes, and distributing within the selection three. */
  | 'more-shapes-required'
  /** Ungrouping needs a selected group. */
  | 'group-required'
  /** Merging needs several selected cells, and distributing two rows or columns. */
  | 'cell-range-required'
  /** Splitting needs a merged cell. */
  | 'merged-cell-required'
  /** Cropping, replacing and resetting need one selected picture. */
  | 'picture-required'
  /** Media commands need one selected video or audio. */
  | 'media-required'
  /** The session does not hold a media shape's bytes, as for a file linked outside the deck. */
  | 'media-unavailable'
  /** Chart data commands need one selected chart. */
  | 'chart-required'
  /** The selected chart's data cannot be edited: see `PptxChartDataValue.refusal`. */
  | 'chart-not-editable'
  /** Slide commands do not apply while the masters and layouts are shown. */
  | 'master-view'
  /** Section commands need a slide in a section. */
  | 'section-required'
  /** Animation commands need a selected effect, or a selected shape with one. */
  | 'animation-required'
  /** Comment commands need a selected or named comment. */
  | 'comment-required'
  /** Adding and replying need an author, from the arguments or the editor's `commentAuthor`. */
  | 'comment-author-required'
  /** Only a comment's author, the same name and initials, edits its text. */
  | 'not-comment-author'
  /** The match is inside a field, such as a slide number, which a replacement leaves alone. */
  | 'match-not-replaceable'
  /** Legacy comments cannot be resolved. */
  | 'legacy-comments'
  /** A pasted image is over the editor's 8 MiB picture limit. */
  | 'image-too-large'
  /** A pasted image is in a format a picture cannot hold. */
  | 'image-unsupported'
  /** Pasted text holds more paragraphs or runs than the editor inserts at once. */
  | 'paste-too-long'
  | 'review-active'
  /** The canvas diff of a proposal has not painted yet; reported by the canvas review control. */
  | 'preview-pending'
  /** The canvas diff of a proposal could not be laid out; reported by the canvas review control. */
  | 'preview-failed'
  | 'proposal-stale'
  | 'proposal-not-found'
  | 'proposals-unavailable'
  | 'host-disabled'
  | 'unsupported-command'
  | 'invalid-arguments'
  | 'permission-denied'
  | 'unsupported-policy'
  | 'plugin-unavailable';

/**
 * Why an executed command did not complete.
 * @experimental
 */
export type PptxCommandFailureCode =
  | PptxCommandDisabledCode
  | 'input-failed'
  | 'document-replaced'
  | 'target-changed'
  | 'gesture-active'
  | 'command-failed'
  | 'aborted';

/**
 * One choice of a selector command.
 * @experimental
 */
export interface PptxCommandOption<K extends PptxCommandId = PptxCommandId> {
  args: PptxCommandArgs[K];
  label: string;
  /** Whether this choice is available and current, as `getState(id, args)` reports it. */
  state: CommandState<never, PptxCommandDisabledCode>;
}

/**
 * Serializable state of one PPTX command. Without arguments it describes the
 * control, including its choices; with arguments, that one choice.
 * @experimental
 */
export type PptxCommandState<K extends PptxCommandId = PptxCommandId> = CommandState<
  PptxCommandValues[K],
  PptxCommandDisabledCode
> & {
  /** Choices a selector presents, in display order. */
  options?: readonly PptxCommandOption<K>[];
};

/**
 * A keyboard binding; `Mod` is Cmd on macOS and Ctrl elsewhere.
 * @experimental
 */
export interface PptxCommandShortcut<K extends PptxCommandId = PptxCommandId> {
  chord: string;
  args: PptxCommandArgs[K];
}

/**
 * Static, serializable description of a command.
 * @experimental
 */
export interface PptxCommandDescriptor<K extends PptxCommandId = PptxCommandId> {
  id: K;
  labelKey: TranslationKey;
  mutatesDocument: boolean;
  shortcuts: readonly PptxCommandShortcut<K>[];
}

/** @experimental */
export type PptxCommandStatus = 'executed' | 'noop' | 'opened' | 'requested';

/**
 * What a command reports once it changed the document: the thread `addComment` started, already
 * the selected one, and how many matches `replaceAll` replaced and left alone in fields.
 * @experimental
 */
export interface PptxCommandOutputs {
  addComment: { commentId: string };
  replaceAll: { replaced: number; skipped: number };
}

/** @experimental */
export type PptxCommandOutput<K extends PptxCommandId = PptxCommandId> =
  K extends keyof PptxCommandOutputs ? PptxCommandOutputs[K] : never;

/**
 * Outcome of {@link PptxCommandStore.execute}: `executed` changed something,
 * `noop` was valid but changed nothing, `opened` showed a picker or panel,
 * and `requested` handed the change to the host. `output` carries what the
 * commands of {@link PptxCommandOutputs} report.
 * @experimental
 */
export type PptxCommandResult<K extends PptxCommandId = PptxCommandId> =
  | { ok: true; status: PptxCommandStatus; output?: PptxCommandOutput<K> }
  | { ok: false; failure: CommandReason<PptxCommandFailureCode> };

/**
 * A command a plugin contributes, registered as `plugin:<pluginId>/<localId>`.
 * @experimental
 */
export type PptxPluginCommandId = `plugin:${string}/${string}`;

/**
 * Static description of a contributed command.
 * @experimental
 */
export interface PptxPluginCommandDescriptor {
  id: PptxPluginCommandId;
  label: string;
  mutatesDocument: boolean;
  shortcuts: readonly { chord: string; args: null }[];
}

/**
 * State of a contributed command; the plugin chooses its own disabled codes.
 * @experimental
 */
export type PptxPluginCommandState = CommandState;

/**
 * Outcome of a contributed command: a plugin-defined failure, or a refused edit batch as-is.
 *
 * @experimental The plugin API may change in minor releases.
 */
export type PptxPluginCommandResult = PluginCommandResult<PptxCommandStatus, PptxEditRefusal>;

/**
 * The command authority of one editor, shared by built-in and host chrome.
 * @experimental
 */
export interface PptxCommandStore {
  getDescriptor<K extends PptxCommandId>(id: K): PptxCommandDescriptor<K>;
  /** Null while no active plugin contributes `id`. */
  getDescriptor(id: PptxPluginCommandId): PptxPluginCommandDescriptor | null;
  /** Snapshots are stable until the state changes; pass `args` to evaluate one option. */
  getState<K extends PptxCommandId>(id: K, args?: PptxCommandArgs[K]): PptxCommandState<K>;
  getState(id: PptxPluginCommandId, args?: null): PptxPluginCommandState;
  subscribe(listener: () => void): () => void;
  /** Runs after input accepted before the call; availability is checked again first. */
  execute<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K]): Promise<PptxCommandResult<K>>;
  /** Runs a contributed command with its plugin's own clients, outside the input queue. */
  execute(id: PptxPluginCommandId, args: null): Promise<PptxPluginCommandResult>;
}
