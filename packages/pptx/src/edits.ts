/**
 * Versioned reads and version-checked edit batches over one presentation session. Every shape
 * here is plain JSON so it can cross a worker boundary unchanged; the semantics live in Rust.
 *
 * Text offsets are half-open, story-local UTF-16 positions. A story reads as its paragraphs'
 * text joined by `\n` with no trailing separator; soft line breaks read as `\n` too, and
 * `PptxParagraphText` tells them apart. Slide, shape, story and paragraph ids anchor targets
 * within one session; they are not promised to survive save and reopen.
 */

import type {
  EditSuccess,
  OperationFailure,
  OperationRefusal,
  ValidationSuccess,
} from '../../../shared/host-contracts/edits';
import type {
  AnimationClass,
  AnimationDirection,
  AnimationEffectName,
  AnimationPatch,
  AnimationTrigger,
  SlideTransitionPatch,
} from './types';
import type {
  PictureCropFractions,
  PictureMedia,
  PlaceholderMapping,
  SlideSize,
  SlideSizeMode,
  TableAxis,
  TableBorderDraft,
  TableCellRange,
  TableDraft,
  TableStyleOptions,
} from './types';
import type { ChartDataSnapshot, ChartTable, CommentSnapshot, MediaDraft, MediaOptionsPatch, ThemeColorSlot, ThemeDefinition,
  ThemeFontSlot } from './types';
import type {
  ArrangeMode,
  ArrangeRelative,
  HyperlinkTarget,
  LineDraft,
  ParagraphAlignment,
  ParagraphPropertiesPatch,
  ShapeFill,
  ShapeOutline,
  ShapeRect,
  ShapeStroke,
  SlideSnapshot,
  TextAutofitMode,
  TextStyle,
  TextStylePatch,
  ZOrder,
} from './types';

export type {
  EditSuccess,
  OperationFailure,
  OperationRefusal,
  ValidationSuccess,
} from '../../../shared/host-contracts/edits';

/** Provenance only: it selects neither permissions nor history. */
export type PptxEditSource = 'host' | 'agent';

/** `separate`: exactly one undo step. `none`: outside undo history, keeping existing entries. */
export type PptxEditHistory = 'separate' | 'none';

export interface PptxSlideTarget {
  slideId: string;
}

/** A shape addressed through the slide that owns it. */
export interface PptxShapeTarget extends PptxSlideTarget {
  shapeId: string;
}

/**
 * A text story addressed through its slide and owning shape. Targets reject unknown fields, so
 * copy the ids off a read record rather than passing the record itself.
 */
export interface PptxStoryTarget extends PptxShapeTarget {
  storyId: string;
}

export interface PptxTextRange extends PptxStoryTarget {
  start: number;
  end: number;
}

/**
 * An explicit range, or the one paragraph-local match of `text`: exact and case-sensitive unless
 * `matchCase` is false, a whole word with `wholeWord`. `findAllText` and replace all instead
 * ignore case unless `matchCase` is true.
 */
export type PptxTextTarget =
  | ({ kind: 'range' } & PptxTextRange)
  | { kind: 'search'; within: PptxStoryTarget; text: string; matchCase?: boolean; wholeWord?: boolean };

/** Refuses the step unless its target currently reads exactly `text`. */
export interface PptxTextGuard {
  text: string;
}

/**
 * One batch step. Insertion, replacement and deletion stay inside one paragraph; formatting,
 * alignment, paragraph properties and links may span paragraphs of one story. A step that sets
 * paragraph alignment or properties may not share a paragraph with another step of the batch. Geometry, fill and outline steps address shapes at
 * the top of a slide, and fill and outline only preset shapes. A step over several shapes may not
 * share a shape with another step of the batch.
 */
export type PptxEditStep =
  | {
      op: 'insertText';
      target: PptxTextTarget;
      at: 'start' | 'end';
      text: string;
      expect?: PptxTextGuard;
    }
  | { op: 'replaceText'; target: PptxTextTarget; text: string; expect?: PptxTextGuard }
  | { op: 'deleteText'; target: PptxTextTarget; expect?: PptxTextGuard }
  | { op: 'formatText'; target: PptxTextTarget; patch: TextStylePatch; expect?: PptxTextGuard }
  | {
      op: 'setParagraphAlignment';
      target: PptxTextTarget;
      /** `null` restores the inherited alignment. */
      alignment: ParagraphAlignment | null;
      expect?: PptxTextGuard;
    }
  | {
      op: 'setParagraphProperties';
      target: PptxTextTarget;
      /** Lists, list levels and spacing for every paragraph the target touches. */
      properties: ParagraphPropertiesPatch;
      expect?: PptxTextGuard;
    }
  | {
      op: 'setTextLink';
      target: PptxTextTarget;
      /** An address or a slide of the deck; `null` removes the text's links, the file's too. */
      link: HyperlinkTarget | null;
      expect?: PptxTextGuard;
    }
  | { op: 'setSlideNotes'; target: PptxSlideTarget; text: string; expect?: PptxTextGuard }
  | {
      op: 'setSlideBackground';
      target: PptxSlideTarget;
      /** A solid or gradient fill; `null` removes the slide's own background. */
      background: ShapeFill | null;
      /** The effective background, as `snapshot()` reports it. */
      expect?: { background: ShapeFill | null };
    }
  | { op: 'setShapeRect'; target: PptxShapeTarget; rect: ShapeRect; expect?: { rect: ShapeRect } }
  | { op: 'setShapeAdjust'; target: PptxShapeTarget; adjustments: Record<string, number> }
  | {
      op: 'setShapeFill';
      target: PptxShapeTarget;
      /** A `#RRGGBB` solid fill; `null` removes the fill. */
      color: string | null;
      /** The authored fill, as `snapshot()` reports it. */
      expect?: { fill: ShapeFill | null };
    }
  | {
      op: 'setShapeStroke';
      target: PptxShapeTarget;
      stroke: ShapeStroke;
      /** The authored outline, as `snapshot()` reports it. */
      expect?: { outline: ShapeOutline | null };
    }
  | {
      op: 'setShapeTransform';
      /** Any shape of the slide, also inside a group. */
      target: PptxShapeTarget;
      /** Degrees clockwise, stored in 0..360. */
      rotationDeg?: number;
      flipH?: boolean;
      flipV?: boolean;
    }
  | {
      op: 'arrangeShapes';
      target: PptxSlideTarget;
      /** Top-level shapes. */
      shapeIds: string[];
      mode: ArrangeMode;
      /** The slide for one shape and the shapes' own box for several, unless given. */
      relative?: ArrangeRelative;
    }
  /** Two or more top-level shapes, not placeholders or tables; the receipt names the group. */
  | { op: 'groupShapes'; target: PptxSlideTarget; shapeIds: string[] }
  /** Top-level groups; the receipt names their children. */
  | { op: 'ungroupShapes'; target: PptxSlideTarget; shapeIds: string[] }
  /** Copies top-level shapes on top of the slide, moved by `dx`, `dy` EMU; the receipt names the copies. */
  | { op: 'duplicateShapes'; target: PptxSlideTarget; shapeIds: string[]; dx?: number; dy?: number }
  /** Removes shapes, top-level or inside groups. */
  | { op: 'removeShapes'; target: PptxSlideTarget; shapeIds: string[] }
  /** Moves top-level shapes in the slide's paint order together. */
  | { op: 'reorderShapes'; target: PptxSlideTarget; shapeIds: string[]; order: ZOrder }
  /** Draws a line on top of the slide; the receipt names it. */
  | { op: 'addLine'; target: PptxSlideTarget; line: LineDraft }
  /** Crops a picture by fractions of its image at each edge, keeping the image where it is. */
  | { op: 'cropPicture'; target: PptxShapeTarget; crop: PictureCropFractions }
  /** Puts a new image in a picture's frame, cropped around its center to fill it. */
  | { op: 'replacePicture'; target: PptxShapeTarget; picture: PictureMedia }
  /** Shows a picture's whole image again; `size` also gives it its own size, fitted to the slide. */
  | { op: 'resetPicture'; target: PptxShapeTarget; size?: boolean }
  /** A shape's alternative text; absent fields stay and empty strings clear them. */
  | { op: 'setAltText'; target: PptxShapeTarget; title?: string; description?: string; decorative?: boolean }
  /**
   * Replaces a chart's data: its caches, and its workbook when the file holds it. Refused with
   * `unsupported` for a chart whose data cannot be edited and `invalid-step` for a table past the
   * limits or with a value count that does not match the categories.
   * @experimental
   */
  | { op: 'setChartData'; target: PptxShapeTarget; table: ChartTable }
  /**
   * Gives every master a built-in theme by id, or `theme` in full: its colours, fonts and name.
   * Shapes and text that take theirs from the theme follow. One theme step per batch.
   * @experimental
   */
  | { op: 'applyTheme'; builtin: string; theme?: never }
  | { op: 'applyTheme'; theme: ThemeDefinition; builtin?: never }
  /** Sets one colour of the deck's theme as `#RRGGBB`. @experimental */
  | { op: 'setThemeColor'; slot: ThemeColorSlot; color: string }
  /** Sets the theme's heading or body typeface. @experimental */
  | { op: 'setThemeFont'; slot: ThemeFontSlot; typeface: string }
  /**
   * Adds a video or audio file on top of the slide as a picture that plays it, with a poster
   * frame; the receipt names it. Refused with `invalid-step` for types the editor does not add and
   * files past `MAX_MEDIA_BYTES`.
   * @experimental
   */
  | { op: 'addMedia'; target: PptxSlideTarget; media: MediaDraft }
  /** Changes how the slideshow plays a media shape; `unsupported` for a shape that plays none. @experimental */
  | { op: 'setMediaOptions'; target: PptxShapeTarget; options: MediaOptionsPatch }
  /** Adds a table on top of the slide; the receipt names it. */
  | { op: 'addTable'; target: PptxSlideTarget; table: TableDraft }
  /**
   * Inserts a row before or after row `index`, copying its formatting, with optional text per cell.
   * Row, column, merge and split steps take the whole table: no other step of the batch may touch it.
   */
  | { op: 'insertTableRow'; target: PptxShapeTarget; index: number; position: 'before' | 'after'; cells?: string[] }
  | { op: 'deleteTableRow'; target: PptxShapeTarget; index: number }
  /** `split` halves column `index`'s width for the new one; `copy` gives it the same width and widens the table. */
  | {
      op: 'insertTableColumn';
      target: PptxShapeTarget;
      index: number;
      position: 'before' | 'after';
      cells?: string[];
      width?: 'split' | 'copy';
    }
  | { op: 'deleteTableColumn'; target: PptxShapeTarget; index: number }
  /** A solid `#RRGGBB` fill on the range's cells; `null` gives them no fill. Combines with other cell steps. */
  | { op: 'setTableCellFill'; target: PptxShapeTarget; range: TableCellRange; color: string | null }
  | { op: 'setTableCellBorders'; target: PptxShapeTarget; range: TableCellRange; border: TableBorderDraft }
  /** Merges the range, grown to whole merges, moving its text into the first cell. */
  | { op: 'mergeTableCells'; target: PptxShapeTarget; range: TableCellRange }
  /** Splits the merged cell that covers `row`, `column` back into its cells. */
  | { op: 'splitTableCell'; target: PptxShapeTarget; row: number; column: number }
  /** Gives the rows or columns of `range`, or the whole table, the same size. */
  | { op: 'distributeTable'; target: PptxShapeTarget; axis: TableAxis; range?: TableCellRange }
  | { op: 'setTableStyleOptions'; target: PptxShapeTarget; options: TableStyleOptions }
  /**
   * A slide after slide `after`, at `index`, or at the end, on `layoutPartPath` with that layout's text
   * placeholders; the receipt names the slide and its placeholders. Slide steps run in request order,
   * each on the deck the earlier ones left.
   */
  | { op: 'insertSlide'; after?: string; index?: number; layoutPartPath?: string }
  /** Copies a slide to `index`, or right after it; the receipt names the copy and its shapes. */
  | { op: 'duplicateSlide'; target: PptxSlideTarget; index?: number }
  /** Deletes a slide; a deck keeps at least one. */
  | { op: 'deleteSlide'; target: PptxSlideTarget }
  /**
   * Moves a slide to deck `index`; with `sectionId`, into that section, `index` lying within it
   * once the slide has left its place, its start included, so a slide can open a later section or
   * fill an empty one. Without it the slide joins the section of the slide before it.
   */
  | { op: 'moveSlide'; target: PptxSlideTarget; index: number; sectionId?: string }
  /** Puts a slide on another layout of its master; `placeholders` moves placeholder shapes onto the layout's. */
  | { op: 'setSlideLayout'; target: PptxSlideTarget; layoutPartPath: string; placeholders?: PlaceholderMapping[] }
  /** A text box on top of the slide, `\n` separating the paragraphs of `text`; the receipt names it. */
  | {
      op: 'addTextBox';
      target: PptxSlideTarget;
      rect: ShapeRect;
      text?: string;
      style?: TextStyle;
      autofit?: TextAutofitMode;
      name?: string;
    }
  /** A preset shape on top of the slide with a solid `#RRGGBB` fill, an outline and centred text; the receipt names it. */
  | {
      op: 'addShape';
      target: PptxSlideTarget;
      geometry: string;
      rect: ShapeRect;
      fill?: string;
      stroke?: ShapeStroke;
      text?: string;
      style?: TextStyle;
      name?: string;
    }
  /** A picture on top of the slide; the receipt names it. */
  | { op: 'addPicture'; target: PptxSlideTarget; rect: ShapeRect; picture: PictureMedia; name?: string }
  /** Hides a slide from the slideshow, or shows it again; a batch that would leave no slide shown is refused as `invalid-step`. */
  | { op: 'setSlideHidden'; target: PptxSlideTarget; hidden: boolean }
  /** Stretches an image over the slide as its background, checked as a picture's image is. */
  | { op: 'setSlideBackgroundPicture'; target: PptxSlideTarget; picture: PictureMedia }
  /**
   * Starts a section at slide `before`; in a deck without sections the slides before it go to a
   * first section named `firstName`, `Default Section` when omitted. The receipt names it.
   */
  | { op: 'addSection'; before: PptxSlideTarget; name: string; firstName?: string }
  | { op: 'renameSection'; target: PptxSectionTarget; name: string }
  /** Removes a section and keeps its slides, which join the section before it, or the next. */
  | { op: 'removeSection'; target: PptxSectionTarget }
  /** Moves a section and its slides so it becomes section `index`. */
  | { op: 'moveSection'; target: PptxSectionTarget; index: number }
  /**
   * Resizes the slides; `scale`, the default, scales what slides, layouts and masters hold by one
   * factor to fit, centred: places, sizes, the text sizes runs set, line widths, text insets and
   * comment places. `keep` leaves it in place.
   */
  | { op: 'setSlideSize'; size: SlideSize; mode?: SlideSizeMode }
  /** Changes the slide's transition: each field given replaces that field. */
  | { op: 'setSlideTransition'; target: PptxSlideTarget; transition: SlideTransitionPatch }
  /**
   * Adds an effect on a shape at the top of its slide, last in the sequence or at `index`; the
   * receipt names it in `animationIds`. A by-paragraph build takes a shape with text.
   */
  | {
      op: 'addAnimation';
      target: PptxShapeTarget;
      class: Exclude<AnimationClass, 'path' | 'verb' | 'media'>;
      effect: AnimationEffectName;
      direction?: AnimationDirection;
      amount?: number;
      trigger?: AnimationTrigger;
      delayMs?: number;
      durationMs?: number;
      byParagraph?: boolean;
      index?: number;
    }
  /** Changes an effect's settings; an effect the deck does not model takes only a trigger or delay. */
  | { op: 'setAnimation'; target: PptxAnimationTarget; patch: AnimationPatch }
  | { op: 'removeAnimation'; target: PptxAnimationTarget }
  /** Moves an effect to `index` of its slide's sequence. */
  | { op: 'moveAnimation'; target: PptxAnimationTarget; index: number }
  /**
   * Adds a comment at a point of the slide, in EMU, or on a shape of it, whose top right it takes
   * without a point; the receipt names it in `commentIds`. `created` defaults to now.
   */
  | {
      op: 'addComment';
      target: PptxSlideTarget;
      shapeId?: string;
      author: string;
      initials?: string;
      text: string;
      xEmu?: number;
      yEmu?: number;
      created?: string;
    }
  /** Replies to a comment that is not a reply; the receipt names the reply in `commentIds`. */
  | {
      op: 'replyToComment';
      target: PptxCommentTarget;
      author: string;
      initials?: string;
      text: string;
      created?: string;
    };

/** A comment or reply of the deck. */
export interface PptxCommentTarget {
  commentId: string;
}

export interface PptxSectionTarget {
  sectionId: string;
}

/** One effect of a slide's sequence. */
export interface PptxAnimationTarget {
  slideId: string;
  animationId: string;
}

export interface PptxEditRequest {
  /** The version the targets were read at; a changed deck refuses with `stale-version`. */
  expectVersion: string;
  /** Defaults to `host`. */
  source?: PptxEditSource;
  /** Defaults to `separate`. */
  history?: PptxEditHistory;
  steps: readonly PptxEditStep[];
}

/** `read-only` comes only from an editor host that does not accept edits, never from a session. */
export type PptxEditFailureCode =
  | 'stale-version'
  | 'missing-target'
  | 'ambiguous-target'
  | 'content-mismatch'
  | 'overlapping-steps'
  | 'unsupported'
  | 'invalid-step'
  | 'limit-exceeded'
  | 'read-only';

export type PptxEditTarget =
  | PptxTextTarget
  | ({ kind: 'story' } & PptxStoryTarget)
  | ({ kind: 'shape' } & PptxShapeTarget)
  | ({ kind: 'slide' } & PptxSlideTarget)
  | ({ kind: 'section' } & PptxSectionTarget)
  | { kind: 'deck' }
  | ({ kind: 'animation' } & PptxAnimationTarget)
  | ({ kind: 'comment' } & PptxCommentTarget);

export type PptxEditFailure = OperationFailure<PptxEditFailureCode, PptxEditTarget>;

export type PptxEditRefusal = OperationRefusal<PptxEditFailure>;

/** What one step did. Text targets describe the final state; a deletion reports its collapsed boundary. */
export interface PptxEditReceipt {
  stepIndex: number;
  changed: boolean;
  target: PptxEditTarget;
  /**
   * The shapes a structural step made: a group, ungrouped children, copies, a line, a table, a text
   * box, a shape, a picture, or a new slide's placeholders or copied shapes.
   */
  shapeIds?: string[];
  /** The slide an insertion or copy made. */
  slideIds?: string[];
  /** The section `addSection` made. */
  sectionIds?: string[];
  /** The effect `addAnimation` made. */
  animationIds?: string[];
  /** The comment or reply `addComment` or `replyToComment` made. */
  commentIds?: string[];
}

/** What one step would do at its resolved pre-batch target; it cannot be committed later. */
export interface PptxEditPreview {
  stepIndex: number;
  target: PptxEditTarget;
  wouldChange: boolean;
}

export type PptxEditResult =
  | (EditSuccess<PptxEditReceipt> & {
      source: PptxEditSource;
      changedSlides: string[];
      changedStories: string[];
    })
  | PptxEditRefusal;

export type PptxValidationResult = ValidationSuccess<PptxEditPreview> | PptxEditRefusal;

export interface PptxReadRequest {
  /** Restricts the read to these slides, returned in deck order; every slide when omitted. */
  slideIds?: readonly string[];
}

/** The story offsets of a field result, such as a slide number. */
export interface PptxTextField {
  start: number;
  end: number;
  fieldType?: string;
}

export interface PptxParagraphText {
  list?: import('./structuredExport').PptxExportList | null;
  paragraphId: string;
  /** Story offsets of the paragraph's text; a following separator sits at `end`. */
  start: number;
  end: number;
  /** Story offsets of soft line breaks, which read as `\n` inside the paragraph. */
  lineBreaks: number[];
  /** Field results that text steps leave whole. */
  fields: PptxTextField[];
  /**
   * False when saving could not keep a field once the paragraph changes: the field is empty or
   * left the paragraph's unchanged leading or trailing text. Steps changing it refuse.
   */
  editable: boolean;
}

export interface PptxStoryText extends PptxStoryTarget {
  /** Paragraph texts joined by `\n`. */
  text: string;
  paragraphs: PptxParagraphText[];
}

export type PptxReadResult =
  | {
      ok: true;
      version: string;
      slides: SlideSnapshot[];
      stories: PptxStoryText[];
      /** The comments and replies on the read slides, oldest first. */
      comments?: CommentSnapshot[];
      /** The data of the charts on the read slides; absent when they hold none. @experimental */
      charts?: ChartDataSnapshot[];
    }
  | PptxEditRefusal;

/** A slide, one shape and its descendants, or one story; `storyId` needs `shapeId`. */
export interface PptxFindScope {
  slideId: string;
  shapeId?: string;
  storyId?: string;
}

export interface PptxFindRequest {
  text: string;
  /** The whole deck when omitted. */
  within?: PptxFindScope;
  /** Defaults to 100; at most 10,000. */
  limit?: number;
  /**
   * Defaults to true; false compares letters without their case. `findAllText` and replace all
   * instead ignore case unless `matchCase` is true.
   */
  matchCase?: boolean;
  /** Only occurrences no letter, digit or underscore touches. */
  wholeWord?: boolean;
}

/** One search hit; `range` is reusable as a `{ kind: 'range' }` target. */
export interface PptxFindMatch {
  text: string;
  range: PptxTextRange;
}

export type PptxFindResult =
  | { ok: true; version: string; matches: PptxFindMatch[]; truncated: boolean }
  | PptxEditRefusal;

/** @internal `request` with the current time on comment steps that name none. */
export function stampCommentSteps(request: PptxEditRequest): PptxEditRequest {
  if (!Array.isArray(request?.steps) || !request.steps.some((step) =>
    (step?.op === 'addComment' || step?.op === 'replyToComment') && step.created === undefined)) return request;
  const created = new Date().toISOString();
  return { ...request, steps: request.steps.map((step) =>
    (step.op === 'addComment' || step.op === 'replyToComment') && step.created === undefined ? { ...step, created } : step) };
}
