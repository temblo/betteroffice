// @betteroffice/pptx "./worker" public API surface
// Regenerate: bun scripts/api-surface.ts --write pptx
// ---- collaboration/types.d.ts ----
export type CollaborationUpdateOrigin = 'local' | 'remote';
export interface CollaborationReplica {
    readonly clientId: number;
    encodeStateVector(): Uint8Array;
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
    applyUpdate(update: Uint8Array): unknown;
    onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
    /** Replicas that wrap a PresentationHandle must forward this to it. */
    setCollaborative?(): void;
}
export interface AsyncCollaborationReplica {
    readonly clientId: number;
    encodeStateVector(): Promise<Uint8Array>;
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Promise<Uint8Array>;
    /** Optional. Encodes the update for `remoteStateVector` as chunks of at most `maxChunkBytes`. */
    encodeStateAsUpdateChunks?(remoteStateVector: Uint8Array, maxChunkBytes: number): Promise<Uint8Array[]>;
    applyUpdate(update: Uint8Array): Promise<unknown>;
    /** Optional. Resolves once the worker has merged the updates as a single change. */
    applyUpdateChunks?(updates: readonly Uint8Array[]): Promise<unknown>;
    onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
}
export type CollaborationTransportEvent = {
    type: 'open';
} | {
    type: 'message';
    data: Uint8Array;
} | {
    type: 'close';
    reason?: string;
} | {
    type: 'error';
    error: unknown;
} | {
    type: 'drain';
};
export interface CollaborationTransport {
    /** Starts one connection attempt; transports may also reopen while still subscribed. */
    connect(): void | Promise<void>;
    disconnect(): void | Promise<void>;
    /** Returns true only when the owned frame was accepted; false requires a later drain event. */
    send(data: Uint8Array): boolean;
    onEvent(listener: (event: CollaborationTransportEvent) => void): () => void;
}
export type CollaborationStatus = 'disconnected' | 'connecting' | 'connected' | 'destroyed';
export interface CollaborationStatusChange {
    status: CollaborationStatus;
    synced: boolean;
}
export type CollaborationErrorCode = 'backpressure' | 'protocol' | 'replica' | 'transport';
export declare class CollaborationError extends Error {
    readonly code: CollaborationErrorCode;
    readonly cause: unknown;
    constructor(code: CollaborationErrorCode, message: string, cause?: unknown);
}
export interface CollaborationProviderOptions {
    maxFrameBytes?: number;
    maxMessagesPerFrame?: number;
    maxPendingBytes?: number;
    user?: CollaborationUser;
}
export type CollaborationStatusListener = (change: CollaborationStatusChange) => void;
export type CollaborationErrorListener = (error: CollaborationError) => void;
export interface CollaborationUser {
    name: string;
    color?: string;
}
export interface PptxPresenceUser {
    name: string;
    color: string;
}
export interface PptxPresenceCursor {
    slideId: string;
    shapeId?: string;
}
export interface PptxPresenceState {
    clientId: number;
    clock: number;
    user: PptxPresenceUser;
    cursor: PptxPresenceCursor | null;
}
export interface PptxPresencePeer {
    state: PptxPresenceState;
    lastSeen: number;
    cursorMovedAt: number;
}
export type PptxPresenceListener = (peers: readonly PptxPresencePeer[]) => void;
export interface PptxPresence {
    readonly peers: readonly PptxPresencePeer[];
    setCursor(cursor: PptxPresenceCursor | null): void;
    onPresence(listener: PptxPresenceListener): () => void;
}

// ---- edits.d.ts ----
/**
 * Versioned reads and version-checked edit batches over one presentation session. Every shape
 * here is plain JSON so it can cross a worker boundary unchanged; the semantics live in Rust.
 *
 * Text offsets are half-open, story-local UTF-16 positions. A story reads as its paragraphs'
 * text joined by `\n` with no trailing separator; soft line breaks read as `\n` too, and
 * `PptxParagraphText` tells them apart. Slide, shape, story and paragraph ids anchor targets
 * within one session; they are not promised to survive save and reopen.
 */
import type { EditSuccess, OperationFailure, OperationRefusal, ValidationSuccess } from '../../../shared/host-contracts/edits';
import type { AnimationClass, AnimationDirection, AnimationEffectName, AnimationPatch, AnimationTrigger, SlideTransitionPatch } from './types';
import type { PictureCropFractions, PictureMedia, PlaceholderMapping, SlideSize, SlideSizeMode, TableAxis, TableBorderDraft, TableCellRange, TableDraft, TableStyleOptions } from './types';
import type { ChartDataSnapshot, ChartTable, CommentSnapshot, MediaDraft, MediaOptionsPatch, ThemeColorSlot, ThemeDefinition, ThemeFontSlot } from './types';
import type { ArrangeMode, ArrangeRelative, HyperlinkTarget, LineDraft, ParagraphAlignment, ParagraphPropertiesPatch, ShapeFill, ShapeOutline, ShapeRect, ShapeStroke, SlideSnapshot, TextAutofitMode, TextStyle, TextStylePatch, ZOrder } from './types';
export type { EditSuccess, OperationFailure, OperationRefusal, ValidationSuccess, } from '../../../shared/host-contracts/edits';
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
export type PptxTextTarget = ({
    kind: 'range';
} & PptxTextRange) | {
    kind: 'search';
    within: PptxStoryTarget;
    text: string;
    matchCase?: boolean;
    wholeWord?: boolean;
};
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
export type PptxEditStep = {
    op: 'insertText';
    target: PptxTextTarget;
    at: 'start' | 'end';
    text: string;
    expect?: PptxTextGuard;
} | {
    op: 'replaceText';
    target: PptxTextTarget;
    text: string;
    expect?: PptxTextGuard;
} | {
    op: 'deleteText';
    target: PptxTextTarget;
    expect?: PptxTextGuard;
} | {
    op: 'formatText';
    target: PptxTextTarget;
    patch: TextStylePatch;
    expect?: PptxTextGuard;
} | {
    op: 'setParagraphAlignment';
    target: PptxTextTarget;
    /** `null` restores the inherited alignment. */
    alignment: ParagraphAlignment | null;
    expect?: PptxTextGuard;
} | {
    op: 'setParagraphProperties';
    target: PptxTextTarget;
    /** Lists, list levels and spacing for every paragraph the target touches. */
    properties: ParagraphPropertiesPatch;
    expect?: PptxTextGuard;
} | {
    op: 'setTextLink';
    target: PptxTextTarget;
    /** An address or a slide of the deck; `null` removes the text's links, the file's too. */
    link: HyperlinkTarget | null;
    expect?: PptxTextGuard;
} | {
    op: 'setSlideNotes';
    target: PptxSlideTarget;
    text: string;
    expect?: PptxTextGuard;
} | {
    op: 'setSlideBackground';
    target: PptxSlideTarget;
    /** A solid or gradient fill; `null` removes the slide's own background. */
    background: ShapeFill | null;
    /** The effective background, as `snapshot()` reports it. */
    expect?: {
        background: ShapeFill | null;
    };
} | {
    op: 'setShapeRect';
    target: PptxShapeTarget;
    rect: ShapeRect;
    expect?: {
        rect: ShapeRect;
    };
} | {
    op: 'setShapeAdjust';
    target: PptxShapeTarget;
    adjustments: Record<string, number>;
} | {
    op: 'setShapeFill';
    target: PptxShapeTarget;
    /** A `#RRGGBB` solid fill; `null` removes the fill. */
    color: string | null;
    /** The authored fill, as `snapshot()` reports it. */
    expect?: {
        fill: ShapeFill | null;
    };
} | {
    op: 'setShapeStroke';
    target: PptxShapeTarget;
    stroke: ShapeStroke;
    /** The authored outline, as `snapshot()` reports it. */
    expect?: {
        outline: ShapeOutline | null;
    };
} | {
    op: 'setShapeTransform';
    /** Any shape of the slide, also inside a group. */
    target: PptxShapeTarget;
    /** Degrees clockwise, stored in 0..360. */
    rotationDeg?: number;
    flipH?: boolean;
    flipV?: boolean;
} | {
    op: 'arrangeShapes';
    target: PptxSlideTarget;
    /** Top-level shapes. */
    shapeIds: string[];
    mode: ArrangeMode;
    /** The slide for one shape and the shapes' own box for several, unless given. */
    relative?: ArrangeRelative;
}
/** Two or more top-level shapes, not placeholders or tables; the receipt names the group. */
 | {
    op: 'groupShapes';
    target: PptxSlideTarget;
    shapeIds: string[];
}
/** Top-level groups; the receipt names their children. */
 | {
    op: 'ungroupShapes';
    target: PptxSlideTarget;
    shapeIds: string[];
}
/** Copies top-level shapes on top of the slide, moved by `dx`, `dy` EMU; the receipt names the copies. */
 | {
    op: 'duplicateShapes';
    target: PptxSlideTarget;
    shapeIds: string[];
    dx?: number;
    dy?: number;
}
/** Removes shapes, top-level or inside groups. */
 | {
    op: 'removeShapes';
    target: PptxSlideTarget;
    shapeIds: string[];
}
/** Moves top-level shapes in the slide's paint order together. */
 | {
    op: 'reorderShapes';
    target: PptxSlideTarget;
    shapeIds: string[];
    order: ZOrder;
}
/** Draws a line on top of the slide; the receipt names it. */
 | {
    op: 'addLine';
    target: PptxSlideTarget;
    line: LineDraft;
}
/** Crops a picture by fractions of its image at each edge, keeping the image where it is. */
 | {
    op: 'cropPicture';
    target: PptxShapeTarget;
    crop: PictureCropFractions;
}
/** Puts a new image in a picture's frame, cropped around its center to fill it. */
 | {
    op: 'replacePicture';
    target: PptxShapeTarget;
    picture: PictureMedia;
}
/** Shows a picture's whole image again; `size` also gives it its own size, fitted to the slide. */
 | {
    op: 'resetPicture';
    target: PptxShapeTarget;
    size?: boolean;
}
/** A shape's alternative text; absent fields stay and empty strings clear them. */
 | {
    op: 'setAltText';
    target: PptxShapeTarget;
    title?: string;
    description?: string;
    decorative?: boolean;
}
/**
 * Replaces a chart's data: its caches, and its workbook when the file holds it. Refused with
 * `unsupported` for a chart whose data cannot be edited and `invalid-step` for a table past the
 * limits or with a value count that does not match the categories.
 * @experimental
 */
 | {
    op: 'setChartData';
    target: PptxShapeTarget;
    table: ChartTable;
}
/**
 * Gives every master a built-in theme by id, or `theme` in full: its colours, fonts and name.
 * Shapes and text that take theirs from the theme follow. One theme step per batch.
 * @experimental
 */
 | {
    op: 'applyTheme';
    builtin: string;
    theme?: never;
} | {
    op: 'applyTheme';
    theme: ThemeDefinition;
    builtin?: never;
}
/** Sets one colour of the deck's theme as `#RRGGBB`. @experimental */
 | {
    op: 'setThemeColor';
    slot: ThemeColorSlot;
    color: string;
}
/** Sets the theme's heading or body typeface. @experimental */
 | {
    op: 'setThemeFont';
    slot: ThemeFontSlot;
    typeface: string;
}
/**
 * Adds a video or audio file on top of the slide as a picture that plays it, with a poster
 * frame; the receipt names it. Refused with `invalid-step` for types the editor does not add and
 * files past `MAX_MEDIA_BYTES`.
 * @experimental
 */
 | {
    op: 'addMedia';
    target: PptxSlideTarget;
    media: MediaDraft;
}
/** Changes how the slideshow plays a media shape; `unsupported` for a shape that plays none. @experimental */
 | {
    op: 'setMediaOptions';
    target: PptxShapeTarget;
    options: MediaOptionsPatch;
}
/** Adds a table on top of the slide; the receipt names it. */
 | {
    op: 'addTable';
    target: PptxSlideTarget;
    table: TableDraft;
}
/**
 * Inserts a row before or after row `index`, copying its formatting, with optional text per cell.
 * Row, column, merge and split steps take the whole table: no other step of the batch may touch it.
 */
 | {
    op: 'insertTableRow';
    target: PptxShapeTarget;
    index: number;
    position: 'before' | 'after';
    cells?: string[];
} | {
    op: 'deleteTableRow';
    target: PptxShapeTarget;
    index: number;
}
/** `split` halves column `index`'s width for the new one; `copy` gives it the same width and widens the table. */
 | {
    op: 'insertTableColumn';
    target: PptxShapeTarget;
    index: number;
    position: 'before' | 'after';
    cells?: string[];
    width?: 'split' | 'copy';
} | {
    op: 'deleteTableColumn';
    target: PptxShapeTarget;
    index: number;
}
/** A solid `#RRGGBB` fill on the range's cells; `null` gives them no fill. Combines with other cell steps. */
 | {
    op: 'setTableCellFill';
    target: PptxShapeTarget;
    range: TableCellRange;
    color: string | null;
} | {
    op: 'setTableCellBorders';
    target: PptxShapeTarget;
    range: TableCellRange;
    border: TableBorderDraft;
}
/** Merges the range, grown to whole merges, moving its text into the first cell. */
 | {
    op: 'mergeTableCells';
    target: PptxShapeTarget;
    range: TableCellRange;
}
/** Splits the merged cell that covers `row`, `column` back into its cells. */
 | {
    op: 'splitTableCell';
    target: PptxShapeTarget;
    row: number;
    column: number;
}
/** Gives the rows or columns of `range`, or the whole table, the same size. */
 | {
    op: 'distributeTable';
    target: PptxShapeTarget;
    axis: TableAxis;
    range?: TableCellRange;
} | {
    op: 'setTableStyleOptions';
    target: PptxShapeTarget;
    options: TableStyleOptions;
}
/**
 * A slide after slide `after`, at `index`, or at the end, on `layoutPartPath` with that layout's text
 * placeholders; the receipt names the slide and its placeholders. Slide steps run in request order,
 * each on the deck the earlier ones left.
 */
 | {
    op: 'insertSlide';
    after?: string;
    index?: number;
    layoutPartPath?: string;
}
/** Copies a slide to `index`, or right after it; the receipt names the copy and its shapes. */
 | {
    op: 'duplicateSlide';
    target: PptxSlideTarget;
    index?: number;
}
/** Deletes a slide; a deck keeps at least one. */
 | {
    op: 'deleteSlide';
    target: PptxSlideTarget;
}
/**
 * Moves a slide to deck `index`; with `sectionId`, into that section, `index` lying within it
 * once the slide has left its place, its start included, so a slide can open a later section or
 * fill an empty one. Without it the slide joins the section of the slide before it.
 */
 | {
    op: 'moveSlide';
    target: PptxSlideTarget;
    index: number;
    sectionId?: string;
}
/** Puts a slide on another layout of its master; `placeholders` moves placeholder shapes onto the layout's. */
 | {
    op: 'setSlideLayout';
    target: PptxSlideTarget;
    layoutPartPath: string;
    placeholders?: PlaceholderMapping[];
}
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
 | {
    op: 'addPicture';
    target: PptxSlideTarget;
    rect: ShapeRect;
    picture: PictureMedia;
    name?: string;
}
/** Hides a slide from the slideshow, or shows it again; a batch that would leave no slide shown is refused as `invalid-step`. */
 | {
    op: 'setSlideHidden';
    target: PptxSlideTarget;
    hidden: boolean;
}
/** Stretches an image over the slide as its background, checked as a picture's image is. */
 | {
    op: 'setSlideBackgroundPicture';
    target: PptxSlideTarget;
    picture: PictureMedia;
}
/**
 * Starts a section at slide `before`; in a deck without sections the slides before it go to a
 * first section named `firstName`, `Default Section` when omitted. The receipt names it.
 */
 | {
    op: 'addSection';
    before: PptxSlideTarget;
    name: string;
    firstName?: string;
} | {
    op: 'renameSection';
    target: PptxSectionTarget;
    name: string;
}
/** Removes a section and keeps its slides, which join the section before it, or the next. */
 | {
    op: 'removeSection';
    target: PptxSectionTarget;
}
/** Moves a section and its slides so it becomes section `index`. */
 | {
    op: 'moveSection';
    target: PptxSectionTarget;
    index: number;
}
/**
 * Resizes the slides; `scale`, the default, scales what slides, layouts and masters hold by one
 * factor to fit, centred: places, sizes, the text sizes runs set, line widths, text insets and
 * comment places. `keep` leaves it in place.
 */
 | {
    op: 'setSlideSize';
    size: SlideSize;
    mode?: SlideSizeMode;
}
/** Changes the slide's transition: each field given replaces that field. */
 | {
    op: 'setSlideTransition';
    target: PptxSlideTarget;
    transition: SlideTransitionPatch;
}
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
 | {
    op: 'setAnimation';
    target: PptxAnimationTarget;
    patch: AnimationPatch;
} | {
    op: 'removeAnimation';
    target: PptxAnimationTarget;
}
/** Moves an effect to `index` of its slide's sequence. */
 | {
    op: 'moveAnimation';
    target: PptxAnimationTarget;
    index: number;
}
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
export type PptxEditFailureCode = 'stale-version' | 'missing-target' | 'ambiguous-target' | 'content-mismatch' | 'overlapping-steps' | 'unsupported' | 'invalid-step' | 'limit-exceeded' | 'read-only';
export type PptxEditTarget = PptxTextTarget | ({
    kind: 'story';
} & PptxStoryTarget) | ({
    kind: 'shape';
} & PptxShapeTarget) | ({
    kind: 'slide';
} & PptxSlideTarget) | ({
    kind: 'section';
} & PptxSectionTarget) | {
    kind: 'deck';
} | ({
    kind: 'animation';
} & PptxAnimationTarget) | ({
    kind: 'comment';
} & PptxCommentTarget);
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
export type PptxEditResult = (EditSuccess<PptxEditReceipt> & {
    source: PptxEditSource;
    changedSlides: string[];
    changedStories: string[];
}) | PptxEditRefusal;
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
export type PptxReadResult = {
    ok: true;
    version: string;
    slides: SlideSnapshot[];
    stories: PptxStoryText[];
    /** The comments and replies on the read slides, oldest first. */
    comments?: CommentSnapshot[];
    /** The data of the charts on the read slides; absent when they hold none. @experimental */
    charts?: ChartDataSnapshot[];
} | PptxEditRefusal;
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
export type PptxFindResult = {
    ok: true;
    version: string;
    matches: PptxFindMatch[];
    truncated: boolean;
} | PptxEditRefusal;
/** @internal `request` with the current time on comment steps that name none. */
export declare function stampCommentSteps(request: PptxEditRequest): PptxEditRequest;

// ---- proposals.d.ts ----
import type { DeckSnapshot, ParagraphAlignment, ShapeDraft, PresetShapeDraft, PictureDraft, ShapeFill, ShapeRect, ShapeSnapshot, ShapeStroke, SlideDisplayList, TextParagraphDraft, TextStyleSnapshot } from './types';
export type ProposalEdit = {
    type: 'addTextBox';
    ref?: string;
    slideId: string;
    draft: ShapeDraft;
} | {
    type: 'addShape';
    ref?: string;
    slideId: string;
    draft: PresetShapeDraft;
} | {
    type: 'addPicture';
    ref?: string;
    slideId: string;
    draft: PictureDraft;
} | {
    type: 'removeShape';
    slideId: string;
    shapeId: string;
} | {
    type: 'reorderShape';
    slideId: string;
    shapeId: string;
    to: 'front' | 'back' | 'forward' | 'backward';
} | {
    type: 'insertTableRow';
    slideId: string;
    shapeId: string;
    index: number;
    position: 'before' | 'after';
    cells?: string[];
} | {
    type: 'deleteTableRow';
    slideId: string;
    shapeId: string;
    index: number;
} | {
    type: 'insertTableColumn';
    slideId: string;
    shapeId: string;
    index: number;
    position: 'before' | 'after';
    cells?: string[];
    width?: 'split' | 'copy';
} | {
    type: 'deleteTableColumn';
    slideId: string;
    shapeId: string;
    index: number;
} | {
    type: 'insertSlide';
    ref?: string;
    afterSlideId: string | null;
    layoutPartPath?: string;
} | {
    type: 'duplicateSlide';
    ref?: string;
    slideId: string;
    afterSlideId?: string | null;
} | {
    type: 'deleteSlide';
    slideId: string;
} | {
    type: 'moveSlide';
    slideId: string;
    afterSlideId: string | null;
} | {
    type: 'replaceText';
    storyId: string;
    start: number;
    end: number;
    text: string;
    style?: Partial<TextStyleSnapshot> | null;
} | {
    type: 'formatText';
    storyId: string;
    start: number;
    end: number;
    patch: Partial<TextStyleSnapshot>;
} | {
    type: 'setParagraphAlignment';
    storyId: string;
    start: number;
    end: number;
    alignment: ParagraphAlignment | 'justLow' | 'dist' | 'thaiDist' | null;
} | {
    type: 'setStoryParagraphs';
    storyId: string;
    paragraphs: TextParagraphDraft[];
} | {
    type: 'setShapeRect';
    slideId: string;
    shapeId: string;
    rect: ShapeRect;
} | {
    type: 'setShapeFill';
    slideId: string;
    shapeId: string;
    color: string | null;
} | {
    type: 'setShapeStroke';
    slideId: string;
    shapeId: string;
    stroke: {
        [K in keyof ShapeStroke]: ShapeStroke[K] | null;
    };
} | {
    type: 'setShapeAdjust';
    slideId: string;
    shapeId: string;
    adjustments: Record<string, number>;
} | {
    type: 'setSlideLayout';
    slideId: string;
    layoutPartPath: string;
    mapping?: [string, number][];
} | {
    type: 'setSlideBackground';
    slideId: string;
    background: ShapeFill | null;
} | {
    type: 'setSlideNotes';
    slideId: string;
    text: string;
};
export interface ProposalStripEntry {
    slideId: string;
    status: 'unchanged' | 'changed' | 'inserted' | 'deleted' | 'moved';
    liveIndex: number | null;
    previewIndex: number | null;
}
export interface ProposalChange {
    kind?: 'content' | 'inserted' | 'deleted' | 'moved';
    beforeIndex?: number | null;
    afterIndex?: number | null;
    slideId: string;
    shapeId: string | null;
    before: ShapeSnapshot | null;
    after: ShapeSnapshot | null;
    oldText: string;
    newText: string;
}
export interface Proposal {
    id: string;
    agentId: string;
    note: string | null;
    edits: ProposalEdit[];
    changes: ProposalChange[];
    staleTargets: string[];
    refs?: Record<string, string>;
}
export interface ProposalPreview {
    proposal: Proposal;
    snapshot: DeckSnapshot;
}
export interface ProposalTextChange {
    storyId: string;
    start: number;
    end: number;
    kind: 'insertion' | 'deletion';
}
export interface ProposalShapeChange {
    shapeId: string;
    kind: 'inserted' | 'deleted' | 'moved' | 'resized' | 'changed' | 'reordered';
}
export interface ProposalDiffSlide extends ProposalPreview {
    shapeChanges?: ProposalShapeChange[];
    frame: SlideDisplayList;
    textChanges: ProposalTextChange[];
    media?: {
        assetId: string;
        bytes: ArrayBuffer;
    }[];
}
export interface ProposalAcceptance {
    proposalId: string;
    applied: boolean;
    snapshot: DeckSnapshot;
}
export declare class StaleProposalError extends Error {
    readonly targets: string[];
    constructor(targets: string[]);
}
export declare class ProposalPictureMediaTooLargeError extends Error {
    readonly totalBytes: number;
    readonly limitBytes: number;
    readonly code = "proposalPictureMediaTooLarge";
    constructor(totalBytes: number, limitBytes?: number);
}

// ---- render/browserFrameImages.d.ts ----
import type { CanvasImageResolver } from './canvas';
export declare function browserFrameImages(options?: {
    maxDimension?: number;
}): {
    resolve(frame: {
        media: ReadonlyMap<string, Uint8Array>;
    }): CanvasImageResolver & {
        release(): void;
    };
    trim(): void;
    dispose(): void;
};
export declare function createBrowserFrameImages(decode: (bytes: Uint8Array, errorMessage: string) => Promise<CanvasImageSource>): {
    resolve(frame: {
        media: ReadonlyMap<string, Uint8Array>;
    }): CanvasImageResolver & {
        release(): void;
    };
    trim(): void;
    dispose(): void;
};

// ---- render/browserImage.d.ts ----
export interface PresentationImageDecodeOptions {
    maxDimension?: number;
}
export declare function imageDecodeScale(source: CanvasImageSource): {
    x: number;
    y: number;
};
export declare function setImageDecodeScale(source: CanvasImageSource, scale: {
    x: number;
    y: number;
}): void;
export declare function browserPresentationImageBlob(bytes: Uint8Array): Blob;
export declare function needsElementDecode(blob: Blob): boolean;
export declare function decodeBrowserPresentationImage(bytes: Uint8Array, errorMessage: string, options?: PresentationImageDecodeOptions): Promise<CanvasImageSource>;
export declare function decodeBrowserImageBlob(blob: Blob, errorMessage: string, options?: PresentationImageDecodeOptions): Promise<CanvasImageSource>;
/**
 * A metafile's display bytes: `resolve`'s replay of it, unless the browser
 * path already draws it (a plain bitmap wrapper). Other images are unchanged.
 * @internal
 */
export declare function metafileImageBytes(bytes: Uint8Array, resolve?: () => Uint8Array | undefined): Uint8Array;

// ---- render/canvas.d.ts ----
import type { ImageEffect, SlideDisplayList } from '../types';
import type { ProposalShapeChange, ProposalTextChange } from '../proposals';
export type CanvasImageResolver = ((assetId: string) => CanvasImageSource | Promise<CanvasImageSource | null> | null) & {
    acquire?(): CanvasImageResolver;
    release?(): void;
};
export interface PaintSlideOptions {
    resolveImage?: CanvasImageResolver;
    maxShadowPixels?: number;
    textChanges?: readonly ProposalTextChange[];
    shapeChanges?: readonly ProposalShapeChange[];
    /** The family a run paints with in place of its own, e.g. an export's private face. */
    fontFamily?: (font: {
        family: string;
        bold: boolean;
        italic: boolean;
        id: number;
    }) => string | undefined;
    /**
     * Makes the faces a slide draws with ready before any text is painted. Without it, text draws with each run's own
     * family, as the host installed it.
     */
    fontCoverage?: PaintFontCoverage;
    /** How a slideshow shows shapes at a moment of their effects, by shape id. */
    shapeStates?: ReadonlyMap<string, ShapePaintState>;
    /** How a slideshow shows the paragraphs of text boxes, by shape id and paragraph index. */
    paragraphStates?: ReadonlyMap<string, ReadonlyMap<number, ShapePaintState>>;
}
/**
 * How a slideshow shows a shape or paragraph at a moment of its effects.
 * @experimental
 */
export interface ShapePaintState {
    hidden?: boolean;
    /** Multiplies the opacity the shape paints with. */
    opacity?: number;
    /** An affine transform `[a, b, c, d, e, f]` in slide pixels, applied before the shape's own. */
    matrix?: readonly [number, number, number, number, number, number];
    /** The slide pixels the shape paints within, before `matrix`. */
    clip?: {
        x: number;
        y: number;
        width: number;
        height: number;
    };
}
/** Prepares the fonts a paint draws text with. */
export interface PaintFontCoverage {
    /**
     * Resolves once every character of `text` can be drawn in `family`, with the family name to draw it with (for
     * example a newer installed revision of the same face).
     */
    prepare(family: string, text: string): Promise<string>;
    /** The newest family to draw prepared text with now; a newer revision holds everything an older one did. */
    latest?(family: string): string | undefined;
    /** False for a style that draws under its own name, whatever the family's other styles do. Defaults to true. */
    covers?(family: string, bold: boolean, italic: boolean): boolean;
}
export type TextFamilies = (family: string, bold?: boolean, italic?: boolean) => string;
export interface SlideCanvasLike {
    width: number;
    height: number;
    style: {
        width: string;
        height: string;
    };
}
/** The backing store a slide needs: a fractional extent covers its last pixel. */
export declare function slideBackingStore(list: Pick<SlideDisplayList, 'width' | 'height'>, dpr: number, scale?: number): {
    width: number;
    height: number;
};
export declare function sizeCanvasForSlide(canvas: SlideCanvasLike, list: Pick<SlideDisplayList, 'width' | 'height'>, dpr: number, scale?: number): void;
export declare function paintSlide(ctx: CanvasRenderingContext2D, list: SlideDisplayList, dpr?: number, scale?: number, options?: PaintSlideOptions): Promise<void>;
/** `getImageData` hands back straight alpha, which is what these are defined on. */
export declare function applyImageEffects(data: Uint8ClampedArray, effects: ImageEffect[]): void;

// ---- session/client.d.ts ----
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';
import { type SessionTransport } from '../../../../shared/office-session/transport';
import type { Promisified, SessionFailure } from '../../../../shared/office-session/types';
import type { OpenPresentationOptions } from '../wasm/loader';
import { type EditorBaseline, type PptxWorkerEditorFrame } from './replay';
import { type PresentationFrame, type PresentationSessionEvents, type PresentationSessionMethods, type PresentationSessionState } from './methods';
/**
 * Options for opening a presentation in a dedicated worker.
 * @experimental
 */
export interface OpenPresentationSessionOptions extends OpenPresentationOptions {
    worker?: () => Worker;
    wasm?: ArrayBuffer | WebAssembly.Module;
}
/**
 * Async presentation access and its current local projection.
 * @experimental
 */
export interface PresentationSession {
    readonly state: PresentationSessionState;
    readonly call: Promisified<Omit<PresentationSessionMethods, 'open' | 'dispose' | 'frame' | 'renderPng'>> & {
        /**
         * @experimental A newer frame call replaces a queued one, which rejects with an error
         * named SessionSuperseded.
         */
        frame(slideIndex: number): Promise<PresentationFrame>;
        /** Draws a slide as PNG bytes in the session's engine. */
        renderPng(target: PptxPngTarget, options?: PptxPngOptions): Promise<Uint8Array>;
    };
    save(): Promise<Uint8Array>;
    on<K extends keyof PresentationSessionEvents>(name: K, listener: (payload: PresentationSessionEvents[K]) => void): () => void;
    onFailure(listener: (failure: SessionFailure) => void): () => void;
    readonly failure: SessionFailure | undefined;
    dispose(): Promise<void>;
}
export interface PresentationEditorConnection {
    readonly failure: SessionFailure | undefined;
    onFailure(listener: (failure: SessionFailure) => void): () => void;
    begin(): Promise<EditorBaseline>;
    frame(slideId: string): Promise<PptxWorkerEditorFrame>;
    dispose(): Promise<void>;
}
export declare function createPresentationEditorClient(bytes: Uint8Array | ArrayBuffer, options: OpenPresentationSessionOptions, transport: SessionTransport): PresentationEditorConnection;
/**
 * Opens a worker session, transferring copies so caller buffers stay usable.
 * @experimental
 */
export declare function openPresentationSession(bytes: Uint8Array | ArrayBuffer, options?: OpenPresentationSessionOptions): Promise<PresentationSession>;
/** Creates a presentation session over an internal transport. */
export declare function createPresentationSession(bytes: Uint8Array | ArrayBuffer, options: OpenPresentationSessionOptions, transport: SessionTransport): Promise<PresentationSession>;

// ---- session/commandClient.d.ts ----
import type { SessionTransport } from '../../../../shared/office-session/transport';
import type { PptxFontFace } from '../types';
import { type PresentationCommandClient, type PresentationCommandOpenOptions } from './commandProtocol';
type CommandFont = Omit<PptxFontFace, 'bytes'> & {
    bytes: Uint8Array | ArrayBuffer;
};
type CommandOpenInput = Omit<PresentationCommandOpenOptions, 'fonts' | 'fallbackFonts'> & {
    fonts?: readonly CommandFont[];
    fallbackFonts?: readonly CommandFont[];
};
export declare function createPresentationCommandClient(bytes: Uint8Array | ArrayBuffer, options: PresentationCommandOpenOptions, transport: SessionTransport): Promise<PresentationCommandClient>;
/** @internal */
export declare function createSharedPresentationCommandClient(bytes: Uint8Array | ArrayBuffer, options: CommandOpenInput, transport: SessionTransport): Promise<PresentationCommandClient>;
export {};

// ---- session/commandCollaboration.d.ts ----
import type { CollaborationPipeChannel } from '../../../../shared/collaboration-pipe/main';
import type { PipeCommandPayload, PipeOutputBatch } from '../../../../shared/collaboration-pipe/protocol';
import type { PptxPresenceCursor, PptxPresencePeer } from '../collaboration/types';
import type { PresentationCommandClient } from './commandProtocol';
type Channel = CollaborationPipeChannel<PptxPresenceCursor, PptxPresencePeer>;
export declare function createPresentationCollaborationPipe(): {
    channel(post: (payload: PipeCommandPayload<PptxPresenceCursor>) => Promise<unknown>): Channel;
    receive(batches: readonly PipeOutputBatch<PptxPresencePeer>[]): void;
    lose(reason: string): void;
};
type Router = ReturnType<typeof createPresentationCollaborationPipe>;
/** @internal */
export declare const presentationCollaborationPipes: {
    get(client: PresentationCommandClient): Router | undefined;
    set(client: PresentationCommandClient, pipe: Router): void;
    delete(client: PresentationCommandClient): void;
};
export {};

// ---- session/commandGeometry.d.ts ----
import type { HitTestResult, PositionedTextLine, SlideDisplayList, SlidePrimitive, TextBoxPrimitive } from '../types';
import type { PresentationCommandFrame, PresentationCommandMotion, PresentationCommandSelected, PresentationCommandSelection } from './commandProtocol';
export interface CommandRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
export interface CommandGeometryLine {
    box: TextBoxPrimitive;
    line: PositionedTextLine;
    transforms: readonly SlidePrimitive[];
}
export interface CommandGeometryIndex {
    hits: {
        primitive: SlidePrimitive;
        transforms: readonly SlidePrimitive[];
        clips: readonly SlidePrimitive[];
        textLength?: number;
    }[];
    lines: Map<string, CommandGeometryLine[]>;
}
type GeometryBounds = Pick<SlidePrimitive, 'x' | 'y' | 'w' | 'h' | 'transform'>;
type CaretLine = Pick<PositionedTextLine, 'columnOffset' | 'x' | 'y' | 'height' | 'start' | 'end' | 'caretStops'>;
type HitPrimitive = GeometryBounds & {
    kind: SlidePrimitive['kind'];
    shapeId?: string;
    storyId?: string;
    placeholderType?: string;
    lines?: CaretLine[];
};
interface NavigationLine {
    line: CaretLine;
}
interface NavigationIndex {
    lines: Map<string, NavigationLine[]>;
}
export interface CommandHitGeometryIndex extends NavigationIndex {
    size?: {
        width: number;
        height: number;
    };
    hits: {
        primitive: HitPrimitive;
        transforms: readonly GeometryBounds[];
        clips: readonly GeometryBounds[];
        textLength?: number;
    }[];
}
export declare function decodeCommandDisplayList(frame: PresentationCommandFrame): SlideDisplayList;
export declare function indexGeometry(list: SlideDisplayList): CommandGeometryIndex;
export declare function indexHitGeometry(list: SlideDisplayList): CommandHitGeometryIndex;
export declare function findLine<T extends NavigationLine>(index: {
    lines: Map<string, T[]>;
}, selection: PresentationCommandSelected | null): T | null;
export declare function transformedRect(transforms: readonly GeometryBounds[], rect: CommandRect): CommandRect;
export declare function selectionGeometry(index: CommandGeometryIndex, selection: PresentationCommandSelected | null): {
    caret: CommandRect | null;
    selectionRects: CommandRect[];
};
export declare function hitGeometry(index: Pick<CommandHitGeometryIndex, 'hits'>, point: {
    x: number;
    y: number;
}, target?: PresentationCommandSelection | null, borderScale?: number): (HitTestResult & {
    affinity?: PresentationCommandSelection['affinity'];
}) | null;
interface CellHit {
    primitive: {
        kind: string;
        shapeId?: string;
        storyId?: string;
    };
    clips: readonly object[];
    textLength?: number;
}
export declare function navigateGeometry(index: NavigationIndex & {
    hits?: readonly CellHit[];
}, selection: PresentationCommandSelected | null, motion: PresentationCommandMotion, extend: boolean, text?: string): PresentationCommandSelection | null;
export {};

// ---- session/commandParentSpace.d.ts ----
import type { ShapeRect } from '../types';
/** An affine map `[a, b, c, d, e, f]`: (x, y) goes to (a·x + c·y + e, b·x + d·y + f). */
export type ShapeMatrix = [number, number, number, number, number, number];
export declare const IDENTITY: ShapeMatrix;
export declare function multiply(outer: ShapeMatrix, inner: ShapeMatrix): ShapeMatrix;
export declare function invertMatrix([a, b, c, d, e, f]: ShapeMatrix): ShapeMatrix | null;
export declare function applyMatrix([a, b, c, d, e, f]: ShapeMatrix, x: number, y: number): {
    x: number;
    y: number;
};
/** A slide vector in EMU as the same vector in a group's space; unchanged at the top of the slide. */
export declare function parentVector(space: {
    matrix: ShapeMatrix;
} | undefined, x: number, y: number): {
    x: number;
    y: number;
};
/** A slide point in EMU as the same point in a group's space; unchanged at the top of the slide. */
export declare function parentPoint(space: {
    matrix: ShapeMatrix;
} | undefined, x: number, y: number): {
    x: number;
    y: number;
};
/** The rotation a shape keeps for its groups to draw it turned by `visual` degrees. */
export declare function ownRotation(space: {
    rotationDeg: number;
    mirrored: boolean;
} | undefined, visual: number): number;
/** Whether a group's space keeps shapes upright on the slide: scaled and moved, never turned or mirrored. */
export declare function uprightSpace(space: {
    matrix: ShapeMatrix;
}): boolean;
/** A rectangle of a group's space as the box it covers on the slide, in EMU. */
export declare function slideBox(space: {
    matrix: ShapeMatrix;
} | undefined, rect: ShapeRect): ShapeRect;

// ---- session/commandProtocol.d.ts ----
import type { FontDecoderMethods } from '../../../../shared/office-session/fontDecoder';
import type { FontCdnConfiguration } from '../../../../shared/office-session/fontCdn';
import type { PipeCommandPayload, PipeOutputBatch } from '../../../../shared/collaboration-pipe/protocol';
import type { PptxPresenceCursor, PptxPresencePeer } from '../collaboration/types';
import type { SessionFailure } from '../../../../shared/office-session/types';
import type { PresentationHandle } from '../wasm/loader';
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';
import type { PptxEditRequest, PptxEditResult, PptxReadRequest, PptxReadResult, PptxStoryTarget } from '../edits';
import type { DeckSnapshot, HyperlinkTarget, MasterSummary, ParagraphAlignment, ParagraphPropertiesPatch, SectionSnapshot, ShapeRect, ShapeDraft, PresetShapeDraft, ShapeReceipt, SlideDisplayList, TextStyle, TextStyleSnapshot } from '../types';
import type { PresentationSessionOpenOptions, PresentationSlideLayoutSummary, PresentationSlideSummary, PresentationWireFrame } from './methods';
import type { SlicedFontRead } from './commandSlicedFonts';
import type { DefaultFontFace } from '../../../../shared/pptxDefaultFonts';
export type PresentationCommandAccessMethods = Pick<PresentationHandle, 'snapshot' | 'story' | 'findText' | 'validateEdits' | 'exportStructured' | 'exportMarkdown' | 'searchText' | 'listProposals' | 'comments' | 'previewProposal' | 'layoutProposalSlide' | 'layoutProposalDiffSlide' | 'layoutProposalDiffSlideById' | 'proposalSlideStrip' | 'layoutSlide' | 'encodeStateVector' | 'encodeStateAsUpdate' | 'slideMotion' | 'findAllText' | 'commentFlavor' | 'chartData' | 'theme' | 'builtinThemes' | 'themeFromFile' | 'shapeMedia' | 'mediaFile'>;
export type PresentationCommandAccessMethod = keyof PresentationCommandAccessMethods;
export type PresentationCommandAccessResult = ReturnType<PresentationCommandAccessMethods[PresentationCommandAccessMethod]>;
export type PresentationCommandMutationMethods = Pick<PresentationHandle, 'insertTableRow' | 'deleteTableRow' | 'insertTableColumn' | 'deleteTableColumn' | 'addTable' | 'setTableCellFill' | 'setTableCellBorders' | 'mergeTableCells' | 'splitTableCell' | 'distributeTable' | 'setTableStyleOptions' | 'setPictureCrop' | 'replacePicture' | 'resetPicture' | 'setShapeAltText' | 'setChartData' | 'applyTheme' | 'applyBuiltinTheme' | 'setThemeColor' | 'setThemeFont' | 'addMedia' | 'setMediaOptions' | 'setShapeFill' | 'setShapeStroke' | 'setShapeAdjust' | 'removeShape' | 'setShapeTransforms' | 'arrangeShapes' | 'groupShapes' | 'ungroupShapes' | 'removeShapes' | 'duplicateShapes' | 'addLine' | 'bringShapeToFront' | 'sendShapeToBack' | 'bringShapeForward' | 'sendShapeBackward' | 'insertSlide' | 'deleteSlide' | 'moveSlide' | 'duplicateSlide' | 'deleteSlides' | 'moveSlides' | 'duplicateSlides' | 'setSlideNotes' | 'addComment' | 'replyToComment' | 'setCommentStatus' | 'setCommentPosition' | 'removeComment' | 'setCommentFlavor' | 'propose' | 'acceptProposal' | 'rejectProposal' | 'setSlidesLayout' | 'setSlideHidden' | 'setSlidesHidden' | 'setSlideBackground' | 'setSlidesBackground' | 'addSection' | 'renameSection' | 'removeSection' | 'moveSection' | 'setSlideSize' | 'materializeMasters' | 'setSlideTransition' | 'setSlidesTransition' | 'addAnimation' | 'setAnimation' | 'removeAnimation' | 'moveAnimation' | 'startCommentThread' | 'setCommentText' | 'replaceAllText'>;
export declare const PRESENTATION_COMMAND_MUTATIONS: readonly ["insertTableRow", "deleteTableRow", "insertTableColumn", "deleteTableColumn", "addTable", "setTableCellFill", "setTableCellBorders", "mergeTableCells", "splitTableCell", "distributeTable", "setTableStyleOptions", "setPictureCrop", "replacePicture", "resetPicture", "setShapeAltText", "setChartData", "applyTheme", "applyBuiltinTheme", "setThemeColor", "setThemeFont", "addMedia", "setMediaOptions", "setShapeFill", "setShapeStroke", "setShapeAdjust", "removeShape", "setShapeTransforms", "arrangeShapes", "groupShapes", "ungroupShapes", "removeShapes", "duplicateShapes", "addLine", "bringShapeToFront", "sendShapeToBack", "bringShapeForward", "sendShapeBackward", "insertSlide", "deleteSlide", "moveSlide", "duplicateSlide", "deleteSlides", "moveSlides", "duplicateSlides", "setSlideNotes", "addComment", "replyToComment", "setCommentStatus", "setCommentPosition", "removeComment", "setCommentFlavor", "propose", "acceptProposal", "rejectProposal", "setSlidesLayout", "setSlideHidden", "setSlidesHidden", "setSlideBackground", "setSlidesBackground", "addSection", "renameSection", "removeSection", "moveSection", "setSlideSize", "materializeMasters", "setSlideTransition", "setSlidesTransition", "addAnimation", "setAnimation", "removeAnimation", "moveAnimation", "startCommentThread", "setCommentText", "replaceAllText"];
export type PresentationCommandMutation = {
    [K in keyof PresentationCommandMutationMethods]: {
        method: K;
        args: Parameters<PresentationCommandMutationMethods[K]>;
    };
}[keyof PresentationCommandMutationMethods];
export interface PresentationCommandIdentity {
    session: string;
    incarnation: string;
}
export interface PresentationCommandBasis {
    epoch: number;
    version: string;
}
export interface PresentationCommandSelection extends PptxStoryTarget {
    kind?: 'shape';
    anchor: number;
    focus: number;
    affinity: 'upstream' | 'downstream';
    goalX?: number;
    /** Whether the selected story's owning shape is an eligible top-level resize target. */
    canResize?: boolean;
}
export interface PresentationCommandObjectSelection extends Omit<PresentationCommandSelection, 'kind'> {
    kind: 'object';
    token: string;
    bounds: ShapeRect;
    rect: ShapeRect | null;
    canMove: boolean;
    canResize: boolean;
    aspectRatioLocked?: boolean;
    units: {
        x: number;
        y: number;
    };
    /** Degrees clockwise the shape is drawn turned by, its groups' included. */
    rotationDeg?: number;
    flipH?: boolean;
    flipV?: boolean;
    /** A straight line, resized by its two ends. */
    line?: boolean;
    /** The group holding the shape, when it is selected inside one. */
    parentId?: string | null;
    /** How the groups above a shape inside one place its own coordinates on the slide. */
    parentSpace?: PresentationCommandParentSpace;
    /** Every selected shape, this one first, when several are selected. */
    members?: PresentationCommandObjectMember[];
}
/** A group's space: `matrix` maps EMU in it to slide EMU, as `[a, b, c, d, e, f]` sends (x, y) to
 * (a·x + c·y + e, b·x + d·y + f); its groups turn it by `rotationDeg` and mirror it when `mirrored`. */
export interface PresentationCommandParentSpace {
    matrix: [number, number, number, number, number, number];
    rotationDeg: number;
    mirrored: boolean;
}
/** One of several selected shapes. */
export interface PresentationCommandObjectMember {
    shapeId: string;
    token: string;
    bounds: ShapeRect;
    rect: ShapeRect | null;
    /** Moves with the selection: it has geometry and no selected group holds it. */
    canMove: boolean;
    rotationDeg?: number;
    parentSpace?: PresentationCommandParentSpace;
}
export type PresentationCommandSelected = PresentationCommandSelection | PresentationCommandObjectSelection;
export interface PresentationCommandObjectTarget {
    slideId: string;
    shapeId: string;
    token: string;
}
export type PresentationCommandSelectionReference = {
    source: 'confirmed';
    selection: PresentationCommandSelection;
} | {
    source: 'afterSeq';
    seq: number;
};
export type PresentationCommandMotion = 'left' | 'right' | 'wordLeft' | 'wordRight' | 'lineStart' | 'lineEnd' | 'storyStart' | 'storyEnd' | 'up' | 'down' | 'nextCell' | 'previousCell';
export type PresentationCommandResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
export type PresentationCommandFrameTag = Pick<PresentationCommandFrame, 'slideId' | 'slideRevision' | 'coversThroughSeq' | 'documentEpoch' | 'incarnation'>;
export interface PresentationCommandInput {
    inputTime: number;
    undoGroup: string;
}
/**
 * One run of formatted pasted text: its style over the text's at the caret, and an `http`,
 * `https`, `mailto` or `tel` link.
 * @experimental
 */
export interface PresentationRichRun {
    text: string;
    style?: TextStyle;
    link?: string;
}
/** @experimental One pasted paragraph, a list item with `list`, at `level` 0 to 8. */
export interface PresentationRichParagraph {
    runs: PresentationRichRun[];
    list?: 'bullet' | 'number';
    level?: number;
}
export interface PresentationCommandTextInput extends PresentationCommandInput {
    at: PresentationCommandSelectionReference;
}
export type PresentationCommandPayloads = {
    setChangeObserver: PresentationCommandInput & {
        enabled: boolean;
    };
    invoke: PresentationCommandInput & PresentationCommandMutation;
    /** An array applies every update in order as one command. */
    applyRemoteUpdate: PresentationCommandInput & {
        bytes: ArrayBuffer | readonly ArrayBuffer[];
    };
    collabPipe: PresentationCommandInput & PipeCommandPayload<PptxPresenceCursor>;
    applyEdits: PresentationCommandInput & {
        request: PptxEditRequest;
    };
    registerFont: PresentationCommandInput & {
        font: {
            family: string;
            bytes: ArrayBuffer;
            bold?: boolean;
            italic?: boolean;
        };
        fallback?: boolean;
    };
    insertSlide: PresentationCommandInput & {
        index: number;
        layoutPartPath?: string;
    };
    /** With `paragraphs`, the new box holds formatted text, as a paste into it would leave it. */
    insertTextBox: PresentationCommandInput & {
        slideId: string;
        draft: ShapeDraft;
        paragraphs?: PresentationRichParagraph[];
    };
    insertShape: PresentationCommandInput & {
        slideId: string;
        draft: PresetShapeDraft;
    };
    insertPicture: PresentationCommandInput & {
        slideId: string;
        name: string;
        rect: ShapeRect;
        contentType: string;
        bytes: ArrayBuffer;
    };
    /**
     * `toggle` adds the shape to the selection or takes it out, `add` adds it. A point inside the selected
     * group with `enter` selects the group's shape under it. `shapeIds` selects those shapes, the first
     * leading, `all` every shape of the slide, and `marquee` the top-level shapes it encloses, in canvas pixels.
     */
    selectObject: PresentationCommandInput & {
        frame: PresentationCommandFrameTag;
        mode?: 'replace' | 'toggle' | 'add';
    } & ({
        x: number;
        y: number;
        scale: number;
        enter?: boolean;
    } | {
        shapeId: string;
    } | {
        shapeIds: string[];
    } | {
        all: true;
    } | {
        marquee: ShapeRect;
    });
    moveShape: PresentationCommandInput & {
        frame: PresentationCommandFrameTag;
    } & ({
        target: PresentationCommandObjectTarget;
        x: number;
        y: number;
    } | {
        at: PresentationCommandSelectionReference;
        shapeId: string;
        delta: {
            x: number;
            y: number;
        };
    });
    setShapeRect: PresentationCommandInput & {
        frame: PresentationCommandFrameTag;
    } & ({
        target: PresentationCommandObjectTarget;
        rect: ShapeRect;
    } | {
        at: PresentationCommandSelectionReference;
        shapeId: string;
        handle: PresentationCommandResizeHandle;
        delta: {
            x: number;
            y: number;
        };
    });
    undo: PresentationCommandInput;
    redo: PresentationCommandInput;
    activateSlide: Partial<PresentationCommandInput> & {
        slideId: string;
    };
    insertText: PresentationCommandTextInput & {
        text: string;
        style?: TextStyle;
    };
    /** With `paragraphs`, a formatted paste whose runs' text, joined by `\n` between paragraphs, is `text`. */
    replaceText: PresentationCommandTextInput & {
        text: string;
        style?: TextStyle;
        paragraphs?: PresentationRichParagraph[];
    };
    formatText: PresentationCommandTextInput & {
        patch: TextStyle;
        toggle?: 'bold' | 'italic' | 'underline' | 'strikethrough';
        fontSizeStep?: {
            direction: 'increase' | 'decrease';
            sizes: readonly number[];
        };
    };
    setParagraphAlignment: PresentationCommandTextInput & {
        alignment: ParagraphAlignment | null;
    };
    setParagraphProperties: PresentationCommandTextInput & {
        properties: ParagraphPropertiesPatch;
    };
    /** At a caret inside a link, edits that link's whole extent. */
    setTextLink: PresentationCommandTextInput & {
        link: HyperlinkTarget | null;
    };
    deleteBackward: PresentationCommandTextInput & {
        unit: 'codePoint';
        count?: number;
    };
    deleteForward: PresentationCommandTextInput & {
        unit: 'codePoint';
        count?: number;
    };
    paragraphBreak: PresentationCommandTextInput;
    moveSelection: PresentationCommandTextInput & {
        motion: PresentationCommandMotion;
        extend: boolean;
    };
    selectAtPoint: PresentationCommandInput & {
        at?: PresentationCommandSelectionReference;
        frame: PresentationCommandFrameTag;
        x: number;
        y: number;
        extend: boolean;
        granularity?: 'character' | 'word' | 'paragraph';
        drag?: boolean;
    };
    setSelection: PresentationCommandInput & {
        selection: PresentationCommandSelection | null;
        at?: PresentationCommandSelectionReference;
    };
    /**
     * Selects the cells of a table from `anchor` to `focus`, grown to whole merges, for the cell
     * commands; the caret goes to the anchor cell. Selecting text or a shape ends it.
     */
    selectTableCells: PresentationCommandInput & {
        slideId: string;
        shapeId: string;
        anchor: PresentationCommandTableCell;
        focus: PresentationCommandTableCell;
    };
    compositionStart: PresentationCommandTextInput & {
        compositionId: string;
    };
    compositionEnd: PresentationCommandInput & {
        compositionId: string;
        cancelled?: boolean;
        at?: PresentationCommandSelectionReference;
    };
    compositionCommit: PresentationCommandTextInput & {
        compositionId: string;
        text: string;
        style?: TextStyle;
    };
    setReadOnly: PresentationCommandInput & {
        readOnly: boolean;
    };
    /**
     * Shows the masters and layouts in place of the slides, so their shapes take the slides' edits,
     * or the slides again. Entering puts the masters into the live model when the editor writes.
     */
    setMasterView: PresentationCommandInput & {
        enabled: boolean;
    };
};
export type PresentationCommandKind = keyof PresentationCommandPayloads;
export type PresentationCommandAdmission = 'view' | 'read' | 'local-write' | 'remote-update' | 'mode';
export declare const PRESENTATION_COMMAND_ADMISSION: Readonly<{
    readonly setChangeObserver: "mode";
    readonly invoke: "local-write";
    readonly applyRemoteUpdate: "remote-update";
    readonly collabPipe: "remote-update";
    readonly applyEdits: "local-write";
    readonly registerFont: "local-write";
    readonly insertSlide: "local-write";
    readonly insertTextBox: "local-write";
    readonly insertShape: "local-write";
    readonly insertPicture: "local-write";
    readonly moveShape: "local-write";
    readonly setShapeRect: "local-write";
    readonly undo: "local-write";
    readonly redo: "local-write";
    readonly insertText: "local-write";
    readonly replaceText: "local-write";
    readonly formatText: "local-write";
    readonly setParagraphAlignment: "local-write";
    readonly setParagraphProperties: "local-write";
    readonly setTextLink: "local-write";
    readonly deleteBackward: "local-write";
    readonly deleteForward: "local-write";
    readonly paragraphBreak: "local-write";
    readonly compositionStart: "local-write";
    readonly compositionCommit: "local-write";
    readonly activateSlide: "view";
    readonly selectObject: "view";
    readonly moveSelection: "view";
    readonly selectAtPoint: "view";
    readonly setSelection: "view";
    readonly selectTableCells: "view";
    readonly compositionEnd: "view";
    readonly setReadOnly: "mode";
    readonly setMasterView: "view";
}>;
export type PresentationCommandIntent = {
    [K in PresentationCommandKind]: {
        kind: K;
        payload: PresentationCommandPayloads[K];
    };
}[PresentationCommandKind];
export type PresentationCommandEnvelope = PresentationCommandIdentity & {
    seq: number;
    basis: PresentationCommandBasis;
    afterSeq?: number;
} & PresentationCommandIntent;
export type PresentationCommandRefusalReason = 'bad-target' | 'invalid-offset' | 'stale-basis' | 'read-only' | 'dependency-refused' | 'invalid-composition' | 'invalid-payload' | 'unsupported' | 'unknown-outcome';
export declare class CommandOutcomeUnknown extends Error {
    readonly seq: number;
    readonly refusal: {
        seq: number;
        reason: 'unknown-outcome';
    };
    constructor(seq: number, message: string);
}
/** Opening needed more than an engine budget allows (today: more than 256 distinct font faces). */
export declare class PptxResourceLimitError extends Error {
    constructor(message: string);
}
export type PresentationCommandFailure = CommandOutcomeUnknown | SessionFailure | PptxResourceLimitError;
export interface PresentationCommandOutcome {
    seq: number;
    status: 'applied' | 'noop' | 'refused' | 'cancelled';
    reason?: PresentationCommandRefusalReason;
    committed: boolean;
}
/** A list marker as a toolbar shows it. */
export type PresentationCommandListState = {
    kind: 'none';
} | {
    kind: 'bullet';
    char: string;
    font: string | null;
} | {
    kind: 'number';
    scheme: string;
    startAt: number;
};
/** The selected paragraphs' lists and spacing; a `null` field differs across them. */
export interface PresentationCommandParagraphState {
    list: PresentationCommandListState | null;
    /** The lowest and highest list level selected. */
    levels: {
        min: number;
        max: number;
    };
    lineSpacing: {
        multiple: number;
    } | {
        points: number;
    } | null;
    /** Points; `null` when mixed or a percentage of the font size. */
    spaceBefore: number | null;
    spaceAfter: number | null;
}
export interface PresentationCommandToolbarContext {
    target: PptxStoryTarget | null;
    textContext?: 'caret' | 'range' | 'shape' | null;
    storedMarks: TextStyle;
    formatting: TextStyleSnapshot | null;
    alignment: ParagraphAlignment | null;
    paragraph?: PresentationCommandParagraphState | null;
    /** The link of the selected text, the file's included; `mixed` when it differs. */
    link?: HyperlinkTarget | 'mixed' | null;
    hyperlink: {
        url: string;
    } | null;
    table: PresentationCommandTableState | null;
    canEditText: boolean;
    echoRun?: 'before' | 'after' | null;
}
export interface PresentationCommandTableCell {
    row: number;
    column: number;
}
/** The table cell holding the caret, and the cells selected around it. */
export interface PresentationCommandTableState {
    shapeId: string;
    /** The caret's cell. */
    row: number;
    column: number;
    /** The table's size; absent where the caret's table could not be read. */
    rows?: number;
    columns?: number;
    /** The selected cells, grown to whole merges, the caret's cell when no cells are selected. */
    range?: {
        firstRow: number;
        firstColumn: number;
        lastRow: number;
        lastColumn: number;
    };
    /** Several cells are selected by `selectTableCells`. */
    cells?: boolean;
    /** The range's fill: `#RRGGBB`, `none` without one, `null` when the cells differ or use another fill. */
    fill?: string | null;
    /** The range is one merged cell, which splitting undoes. */
    merged?: boolean;
    /** The style flags of the table's `a:tblPr`. */
    style?: {
        firstRow: boolean;
        lastRow: boolean;
        firstCol: boolean;
        lastCol: boolean;
        bandRow: boolean;
        bandCol: boolean;
    };
}
/** A selected picture's crop, the fraction of the image cut away at each edge. */
export interface PresentationCommandPictureState {
    crop: {
        left: number;
        top: number;
        right: number;
        bottom: number;
    };
}
/** A selected shape's alternative text. */
export interface PresentationCommandAltTextState {
    title: string;
    description: string;
    decorative: boolean;
}
/** A selected chart: where its data lives and why it cannot be edited, if it cannot. */
export interface PresentationCommandChartState {
    workbook: import('../types').ChartWorkbook;
    refusal: import('../types').ChartDataRefusal | null;
}
/** The selected shapes' geometry and structure; a `null` field differs across them. */
export interface PresentationCommandArrangementState {
    /** Every selected shape, the leading one first. */
    shapeIds: string[];
    /** Selected shapes at the top of the slide, in paint order. */
    topLevelIds: string[];
    /** EMU, in the shape's own coordinate space. */
    x: number | null;
    y: number | null;
    width: number | null;
    height: number | null;
    rotation: number | null;
    flipH: boolean | null;
    flipV: boolean | null;
    lockAspect: boolean | null;
    dash: string | null;
    headEnd: string | null;
    tailEnd: string | null;
    /** Two or more top-level shapes that may share a group. */
    canGroup: boolean;
    /** A selected top-level group. */
    canUngroup: boolean;
    /** Every selected shape may be turned and flipped. */
    canTransform: boolean;
    /** Each selected shape, in `shapeIds` order. */
    items: PresentationCommandArrangedShape[];
}
/** One selected shape's own geometry. */
export interface PresentationCommandArrangedShape {
    shapeId: string;
    /** EMU in its parent's coordinate space; `null` while it has no geometry of its own. */
    rect: ShapeRect | null;
    rotation: number;
    flipH: boolean;
    flipV: boolean;
    lockAspect: boolean;
    group: boolean;
    topLevel: boolean;
    /** Fill, outline and adjustments apply: a preset shape. */
    formattable: boolean;
    geometry: string | null;
    adjustments: Record<string, number>;
    /** Moves with the selection: no selected group holds it. */
    movable: boolean;
    /** How the groups above a shape inside one place `rect` on the slide. */
    parentSpace?: PresentationCommandParentSpace;
}
export interface PresentationCommandEditState {
    readOnly: boolean;
    /** The deck's theme as its first master uses it. */
    theme?: import('../types').DeckTheme | null;
    notes?: {
        slideId: string;
        text: string;
    } | null;
    proposals?: import('../proposals').Proposal[];
    object?: {
        formattable: boolean;
        geometry: string | null;
        fill: string | null;
        stroke: string | null;
        strokeWidth: number | null;
        adjustments: Record<string, number>;
        order: {
            index: number;
            count: number;
        } | null;
        /** A single selected picture. */
        picture?: PresentationCommandPictureState | null;
        /** A single selected shape's alternative text. */
        altText?: PresentationCommandAltTextState | null;
        /** A single selected chart. */
        chart?: PresentationCommandChartState | null;
        /** A single selected media shape's file and playback. */
        media?: import('../types').MediaSnapshot | null;
        arrangement?: PresentationCommandArrangementState;
    } | null;
    canUndo: boolean;
    canRedo: boolean;
    toolbar: PresentationCommandToolbarContext;
}
export interface PresentationCommandFrame extends PresentationWireFrame {
    slideId: string;
    slideRevision: number;
    coversThroughSeq: number;
    documentEpoch: number;
    incarnation: string;
}
export interface PresentationCommandAck extends PresentationCommandIdentity {
    /** Families whose outlines load as text needs them; a paint prepares its text through `readCoverageFont`. */
    slicedFamilies?: string[];
    /** The styles of those families that draw under their own name, as `family|bold|italic`. */
    slicedPlainStyles?: string[];
    epoch: number;
    throughSeq: number;
    version: string;
    selection: PresentationCommandSelected | null;
    editState: PresentationCommandEditState;
    outcomes: PresentationCommandOutcome[];
    dirtySlideIds: string[];
    mutationResult?: unknown;
    change?: PresentationCommandIdentity & {
        throughSeq: number;
        version: string;
        snapshot: DeckSnapshot;
    };
    updates?: {
        bytes: ArrayBuffer;
        origin: 'local' | 'remote';
    }[];
    creation?: ShapeReceipt;
    editResult?: PptxEditResult;
    fontId?: number;
    activeSlideId?: string | null;
    historyThroughSeq?: number;
    slides?: PresentationSlideSummary[];
    size?: {
        width: number;
        height: number;
    };
    /** `p:sldSz/@type`, absent for a custom size. */
    sizeType?: string | null;
    /** The deck's sections in order, empty without any. */
    sections?: SectionSnapshot[];
    /** The masters and layouts in master view order. */
    masters?: MasterSummary[];
    /** `slides` lists the masters and layouts. */
    masterView?: boolean;
    frame?: PresentationCommandFrame | null;
}
export interface PresentationCommandOpenOptions extends PresentationSessionOpenOptions, PresentationCommandIdentity {
    readOnly?: boolean;
    activeSlideIndex?: number;
    collaboration?: boolean;
    observeChanges?: boolean;
    defaultFonts?: boolean;
    slicedFonts?: boolean;
    /** The main thread answers `fontFaceRequest` events before default fonts load. @internal */
    hostFontFaces?: boolean;
}
export interface PresentationCommandOpenResult extends PresentationCommandAck {
    recoveryBaseline?: 'source' | 'update';
    recoveryEngine?: string;
    recoveryUpdate?: ArrayBuffer;
    slides: PresentationSlideSummary[];
    layouts?: PresentationSlideLayoutSummary[];
    size: {
        width: number;
        height: number;
    };
    activeSlideId: string | null;
    frame: PresentationCommandFrame | null;
}
export interface PresentationCommandFence extends PresentationCommandIdentity {
    seq: number;
}
export interface PresentationCommandThumbnailRequest extends PresentationCommandIdentity {
    slideId: string;
    knownRevision?: number;
}
export interface PresentationShapeRectPreviewRequest extends PresentationCommandIdentity {
    basis: PresentationCommandBasis;
    frame: PresentationCommandFrameTag;
    target: PresentationCommandObjectTarget;
    rect: ShapeRect;
}
export type PresentationCommandThumbnailResult = PresentationCommandIdentity & {
    epoch: number;
    slideId: string;
    slideRevision: number;
} & ({
    status: 'unchanged';
} | {
    status: 'refused';
    reason: 'bad-target';
} | {
    status: 'frame';
    frame: PresentationCommandFrame;
});
export interface PresentationCommandSaveResult extends PresentationCommandIdentity {
    epoch: number;
    throughSeq: number;
    version: string;
    bytes: ArrayBuffer;
    recoveryUpdate?: ArrayBuffer;
}
export interface PresentationCommandReadResult extends PresentationCommandAck {
    result: PptxReadResult;
}
export type PresentationCommandMethods = FontDecoderMethods & {
    /** Starts fetching the regular coverage face of each script (`cjk-jp`, `cjk-kr`, `cjk-sc`, `cjk-tc`) before the editor opens. */
    prefetchCoverageFonts(scripts: string[], sliced?: boolean, fontCdn?: FontCdnConfiguration): void;
    /** A sliced face with `text` loaded, unless the caller's revision `have` is still current; null for other families. */
    readCoverageFont(family: string, text: string, have: number | null): SlicedFontRead | null;
    /** The complete sliced faces, for paints that do not prepare their text. */
    wholeCoverageFonts(have: string[]): DefaultFontFace[];
    openCommandEditor(bytes: ArrayBuffer, options: PresentationCommandOpenOptions): PresentationCommandOpenResult;
    command(envelope: PresentationCommandEnvelope): PresentationCommandAck;
    previewShapeRect(request: PresentationShapeRectPreviewRequest): ArrayBuffer;
    thumbnailFrame(request: PresentationCommandThumbnailRequest): PresentationCommandThumbnailResult;
    flushCommandEditor(fence: PresentationCommandFence): PresentationCommandAck;
    saveCommandEditor(fence: PresentationCommandFence): PresentationCommandSaveResult;
    /** Draws a slide as PNG bytes in the worker, after the fenced commands. */
    renderCommandPng(fence: PresentationCommandFence, target: PptxPngTarget, options: Omit<PptxPngOptions, 'signal'>): ArrayBuffer;
    accessCommandEditor(fence: PresentationCommandFence, method: PresentationCommandAccessMethod, args: unknown[]): PresentationCommandAccessResult;
    checkpointCommandEditor(fence: PresentationCommandFence, options?: {
        rebase?: boolean;
    }): PresentationCommandSaveResult;
    prepareCommandPicture(fence: PresentationCommandFence, bytes: ArrayBuffer): ArrayBuffer;
    readEditor(fence: PresentationCommandFence, request?: PptxReadRequest): PresentationCommandReadResult;
};
export type PresentationCommandEvents = {
    ack: PresentationCommandAck;
    collaborationPipe: PipeOutputBatch<PptxPresencePeer>[];
};
/** @internal An intent the worker had not acknowledged, for replay after a crash. */
export interface PresentationPendingIntent {
    seq: number;
    intent: PresentationCommandIntent;
    afterSeq?: number;
}
export interface PresentationCommandClient {
    readonly state: PresentationCommandOpenResult;
    readCoverageFont?(family: string, text: string, have: number | null): Promise<SlicedFontRead | null>;
    wholeCoverageFonts?(have: string[]): Promise<DefaultFontFace[]>;
    dispatch(intent: PresentationCommandIntent, basis?: PresentationCommandBasis): Promise<PresentationCommandAck>;
    flush(seq?: number): Promise<PresentationCommandAck>;
    save(): Promise<Uint8Array>;
    /** Draws a slide as PNG bytes in the worker, after the commands sent so far. */
    renderPng?(target: PptxPngTarget, options?: PptxPngOptions): Promise<Uint8Array>;
    access?<K extends PresentationCommandAccessMethod>(method: K, ...args: Parameters<PresentationCommandAccessMethods[K]>): Promise<ReturnType<PresentationCommandAccessMethods[K]>>;
    takeRecoveryUpdate?(): ArrayBuffer | undefined;
    /** @internal Intents sent to the worker whose acknowledgement has not arrived, in send order, with the command each one follows. */
    pendingIntents?(): PresentationPendingIntent[];
    checkpoint?(options?: {
        rebase?: boolean;
    }): Promise<PresentationCommandSaveResult>;
    preparePicture?(bytes: ArrayBuffer): Promise<ArrayBuffer>;
    read(request?: PptxReadRequest): Promise<PresentationCommandReadResult>;
    previewShapeRect(frame: PresentationCommandFrameTag, target: PresentationCommandObjectTarget, rect: ShapeRect): Promise<SlideDisplayList>;
    thumbnail(slideId: string, knownRevision?: number): Promise<PresentationCommandThumbnailResult>;
    subscribe(listener: (ack: PresentationCommandAck) => void): () => void;
    subscribeFrame(listener: (frame: PresentationCommandFrame) => void): () => void;
    subscribeMedia(listener: (media: PresentationCommandFrame['media']) => void): () => void;
    subscribeUpdate?(listener: (update: Uint8Array, origin: 'local' | 'remote') => void): () => void;
    subscribeFailure(listener: (error: PresentationCommandFailure) => void): () => void;
    dispose(): Promise<void>;
}
export declare const PRESENTATION_COMMAND_METHODS: {
    decodeFontFace: true;
    prefetchCoverageFonts: true;
    readCoverageFont: true;
    wholeCoverageFonts: true;
    openCommandEditor: true;
    command: true;
    previewShapeRect: true;
    thumbnailFrame: true;
    flushCommandEditor: true;
    saveCommandEditor: true;
    renderCommandPng: true;
    readEditor: true;
    prepareCommandPicture: true;
    accessCommandEditor: true;
    checkpointCommandEditor: true;
};

// ---- session/commandSession.d.ts ----
import type { OpenPresentationSessionOptions } from './client';
import type { PresentationCommandClient, PresentationCommandFailure } from './commandProtocol';
import { PptxWorkerEditorFailedError } from './peerHydrationError';
/** @internal */
export interface PptxWorkerSessionOptions extends OpenPresentationSessionOptions {
    readOnly?: boolean;
    observeChanges?: boolean;
    activeSlideIndex?: number;
    /** Loads bundled faces for document families `fonts` does not supply; false fetches none. Defaults to true. */
    defaultFonts?: boolean;
    /** Opens CJK coverage faces in slices that load as text needs them. Defaults to false. */
    slicedFonts?: boolean;
    collaboration?: {
        clientId: number;
        initialUpdate?: Uint8Array;
    };
    signal?: AbortSignal;
    onError?(error: PptxWorkerEditorFailedError): void;
}
/** @internal */
export interface PptxWorkerSession {
    readonly ready: Promise<PresentationCommandClient>;
    readonly failure: PresentationCommandFailure | undefined;
    subscribeFailure(listener: (error: PresentationCommandFailure) => void): () => void;
    dispose(): Promise<void>;
}
/** @internal */
export declare class PptxWorkerUnsupportedError extends Error {
    readonly operation: string;
    readonly alternative?: string | undefined;
    readonly code = "sync-api-unavailable";
    constructor(operation: string, alternative?: string | undefined);
}
/** The engine URL against this page: Turbopack asset hrefs are bare paths. @internal */
export declare function engineFetchUrl(href: string): URL;
/** @internal */
export declare function createPptxWorkerSession(bytes: Uint8Array | ArrayBuffer, options?: PptxWorkerSessionOptions): PptxWorkerSession;

// ---- session/commandSharedInput.d.ts ----
import type { CommandTicket } from '../../../../shared/office-session/commands/types';
import type { PresentationCommandAck, PresentationCommandBasis, PresentationCommandClient, PresentationCommandIntent } from './commandProtocol';
export interface PresentationSharedInput {
    subscribeSent(listener: () => void): () => void;
    cancel?(ticket: CommandTicket): boolean;
    submit(intent: PresentationCommandIntent, basis: PresentationCommandBasis, after?: CommandTicket, waitForAfter?: boolean): {
        ticket: CommandTicket;
        operation: Promise<PresentationCommandAck>;
    };
}
export declare const presentationSharedInputs: {
    get(client: PresentationCommandClient): PresentationSharedInput | undefined;
    set(client: PresentationCommandClient, input: PresentationSharedInput): void;
    delete(client: PresentationCommandClient): void;
};

// ---- session/commandSlicedFonts.d.ts ----
import type { PaintFontCoverage } from '../render/canvas';
/** What the session needs from a progressive face. */
export interface SlicedFontFace {
    readonly revision: number;
    bytes(): ArrayBuffer;
    ensureText(text: string): Promise<number>;
    prefetch(text: string): void;
    chunksOf(text: string): number[];
    loadedChunks(): ReadonlySet<number>;
}
interface ExportFaceHandle {
    replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: {
        id: number;
        bold?: boolean;
        italic?: boolean;
    }) => boolean): void;
}
/** A face's drawable bytes for a realm that keeps its own copy; `bytes` is absent when `have` is still current. */
export interface SlicedFontRead {
    revision: number;
    bytes?: ArrayBuffer;
}
/**
 * Sliced faces are verified in Chromium and Firefox. Safari, iOS browsers (all WebKit) and unknown engines
 * use whole faces.
 */
export declare function slicedFacesSupported(userAgent?: string): boolean;
/**
 * The sliced faces of one session. A paint prepares its text first: the chunks it needs load, and when that
 * changed the face a new revision is installed under its own family name, because a canvas in a worker never sees
 * a replaced face under the same family. If a chunk cannot load the whole face takes over, so no glyph draws blank.
 */
export declare function createSlicedFontFaces(quietMs?: number): {
    coverage: PaintFontCoverage;
    fill: (text: string) => Promise<void>;
    loadedWhole: (family: string) => ArrayBuffer | undefined;
    wholeFaces: (names: readonly string[]) => Promise<{
        family: string;
        bytes: ArrayBuffer;
    }[]>;
    keepsExportFace: (family: string, face: {
        id: number;
        bold?: boolean;
        italic?: boolean;
    }) => boolean;
    families: () => string[];
    exportFamilies: () => string[];
    plainStyles: () => string[];
    supported: () => boolean;
    /** What an acknowledgement carries, so a realm that paints too knows which families are sliced. */
    ack: () => {
        slicedFamilies: string[];
        slicedPlainStyles: string[];
    };
    /** Fills from `read` a moment after fonts land, once for any number of calls. */
    scheduleFill(read: () => string | undefined): void;
    /** Upgrades a face that registered after its family's whole bytes loaded, whatever the ordering. */
    upgradeRegistered(handle: ExportFaceHandle, family: string): void;
    /** Gives export whole faces by font id, and by family for text measured with browser fonts. Rejects if one cannot load. */
    completeExport(handle: ExportFaceHandle): Promise<{
        family: string;
        bold: boolean;
        italic: boolean;
        bytes: Uint8Array;
    }[]>;
    /** Whole faces of the families `have` lacks; one that cannot load is left out. */
    wholeFonts(have: unknown): Promise<{
        family: string;
        bold: boolean;
        italic: boolean;
        bytes: ArrayBuffer;
        kind: "coverage";
    }[]>;
    add(family: string, face: SlicedFontFace, whole: () => Promise<ArrayBuffer>): void;
    has: (family: string) => boolean;
    prefetch(text: string): void;
    /** The face with `text` loaded, for a realm that keeps its own copy at revision `have`. */
    read(family: string, text: string, have: number | null): Promise<SlicedFontRead | undefined>;
    /** The complete face, for paints that cannot wait on coverage. */
    whole(family: string): Promise<ArrayBuffer> | undefined;
    /** Records a style of `family` that loaded as its own whole face, so it draws under its own name. */
    plain(family: string, bold: boolean, italic: boolean): void;
    /** Stops slicing a family a host registered a face for; its older faces still need whole bytes to export. */
    forget(family: string, fontId: number): void;
    dispose(): void;
};
export {};

// ---- session/editPeer.d.ts ----
import type { PresentationEditorConnection } from './client';
import type { DeckSnapshot, HitTestResult } from '../types';
import { type PresentationHandle, type PresentationPeerHandle } from '../wasm/loader';
import { PptxWorkerEditorFailedError } from './peerHydrationError';
import { type PptxWorkerEditorOperation, type PptxWorkerEditorReply } from './replay';
import type { PresentationSessionState } from './methods';
declare const readMethods: readonly ["snapshot", "story", "anchorCaret", "resolveCaretAnchor", "version", "readContent", "findText", "validateEdits", "searchText", "proposalSlideStrip", "layoutProposalDiffSlideById", "isProposalsAvailable", "listProposals", "layoutSlide", "hitTest", "mediaBytes", "metafileSvg", "comments", "canUndo", "canRedo", "undoCaptureMode", "onUpdate"];
export interface PptxWorkerEditorInteractionAccess {
    snapshot(): {
        snapshot: DeckSnapshot;
        keys: Record<string, string>;
    };
    key(index: number): string;
    activate(slideId: string, key: string): boolean;
    hitTest(slideId: string, x: number, y: number): HitTestResult | null;
}
export type PptxWorkerEditorAccess = Pick<PresentationHandle, typeof readMethods[number] | PptxWorkerEditorOperation['method'] | 'clientId'> & {
    readonly interaction: PptxWorkerEditorInteractionAccess;
};
export interface PresentationEditPeer {
    readonly access: PptxWorkerEditorAccess;
    readonly sequence: number;
    readonly acknowledgedSequence: number;
    readonly version: string;
    apply(op: PptxWorkerEditorOperation): PptxWorkerEditorReply;
    flush(): Promise<void>;
    saveAsync(): Promise<Uint8Array>;
    dispose(): void;
}
export declare function createPresentationEditPeer(options: {
    peer: PresentationPeerHandle;
    session: PresentationEditorConnection;
    guard(): void;
    onFailure(error: PptxWorkerEditorFailedError): void;
    onProgress(sequence: number, acknowledgedSequence: number, projection?: PresentationSessionState): void;
}): PresentationEditPeer;
export {};

// ---- session/editorSession.d.ts ----
import { type SessionTransport } from '../../../../shared/office-session/transport';
import { type OpenPresentationSessionOptions } from './client';
import { type PptxWorkerEditorAccess } from './editPeer';
import type { PresentationSessionState } from './methods';
import { PptxWorkerEditorFailedError } from './peerHydrationError';
import { type PptxWorkerEditorFrame, type PptxWorkerEditorOperation, type PptxWorkerEditorReply } from './replay';
export type PptxWorkerEditorStage = 'opening' | 'hydrating' | 'ready' | 'failed' | 'recovering' | 'disposed';
export interface PptxWorkerEditorState {
    readonly stage: PptxWorkerEditorStage;
    readonly sequence: number;
    readonly acknowledgedSequence: number;
    readonly version?: string;
    readonly projection?: PresentationSessionState;
    readonly initialFrame?: PptxWorkerEditorFrame;
    readonly failure?: PptxWorkerEditorFailedError;
}
export interface PptxWorkerEditorOptions extends OpenPresentationSessionOptions {
    collaboration?: unknown;
    signal?: AbortSignal;
    onError?(error: PptxWorkerEditorFailedError): void;
}
export interface PptxWorkerEditorRecovery {
    bytes: Uint8Array;
    recovery: true;
}
export interface PptxWorkerEditorSession {
    readonly state: PptxWorkerEditorState;
    readonly hydrated: boolean;
    readonly failure: PptxWorkerEditorFailedError | undefined;
    subscribe(listener: (state: PptxWorkerEditorState) => void): () => void;
    whenHydrated(): Promise<void>;
    handleAsync(): Promise<PptxWorkerEditorAccess>;
    apply(op: PptxWorkerEditorOperation): PptxWorkerEditorReply;
    flush(): Promise<void>;
    saveAsync(): Promise<Uint8Array>;
    frame(slideId: string): Promise<PptxWorkerEditorFrame>;
    recoverySave(): Promise<PptxWorkerEditorRecovery>;
    dispose(): Promise<void>;
}
export declare function createPptxWorkerEditorSession(bytes: Uint8Array | ArrayBuffer, options?: PptxWorkerEditorOptions): PptxWorkerEditorSession;
export declare function createPresentationEditorSession(bytes: Uint8Array | ArrayBuffer, options: PptxWorkerEditorOptions, transport: SessionTransport): PptxWorkerEditorSession;

// ---- session/fontWorker.d.ts ----
import { type FontDecoder } from '../../../../shared/office-session/fontDecoder';
interface PreparedFontWorker {
    decoder: FontDecoder;
    release(): void;
    take(): Worker;
}
/**
 * Starts the session worker for `source` early and returns a handle to its font decoder; the editor that opens the
 * same `source` object adopts the worker. Preparing the same `source` again shares the worker: each handle is
 * released on its own, and the worker stops when the last one is released. Unless `defaultFonts` is false, the
 * worker also starts fetching the CJK coverage faces the opening slide needs. Pass the `defaultFonts` and
 * `activeSlideIndex` the editor will use.
 */
export declare function preparePresentationFontDecoder(source: Uint8Array | ArrayBuffer, options?: {
    defaultFonts?: boolean;
    activeSlideIndex?: number;
    slicedFonts?: boolean;
}): PreparedFontWorker;
/** The prepared worker for `source`, unless another editor still holds it; that editor's fonts keep loading. */
export declare function takePresentationFontWorker(source: Uint8Array | ArrayBuffer): Worker | undefined;
export {};

// ---- session/frame.d.ts ----
import type { SlideDisplayList } from '../types';
export declare function frameAssetIds(displayList: SlideDisplayList): Set<string>;

// ---- session/methods.d.ts ----
import type { MethodPolicies, SessionState } from '../../../../shared/office-session';
import type { FontCdnConfiguration } from '../../../../shared/office-session/fontCdn';
import type { PptxEditRequest, PptxEditResult, PptxFindRequest, PptxFindResult, PptxReadRequest, PptxReadResult, PptxValidationResult } from '../edits';
import type { SlideBackgroundSummary, SlideDisplayList, SlideTransition } from '../types';
import type { OpenPresentationOptions } from '../wasm/loader';
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';
/** PNG options a session call carries; an abort signal stays on the caller's side. */
export type PresentationPngOptions = Omit<PptxPngOptions, 'signal'>;
/** @experimental */
export interface PresentationFrame {
    displayList: SlideDisplayList;
    version: string;
    epoch: number;
    slideIndex: number;
    media: ReadonlyMap<string, Uint8Array>;
}
/** @experimental */
export type PresentationWireFrame = Omit<PresentationFrame, 'displayList' | 'media'> & {
    displayList: ArrayBuffer;
    media: {
        assetId: string;
        bytes: ArrayBuffer;
    }[];
};
/**
 * A transferable font face.
 * @experimental
 */
export interface PresentationSessionFont {
    family: string;
    bytes: ArrayBuffer;
    bold?: boolean;
    italic?: boolean;
}
/**
 * Structured-cloneable presentation open options.
 * @experimental
 */
export interface PresentationSessionOpenOptions extends Omit<OpenPresentationOptions, 'fonts' | 'fallbackFonts'> {
    fonts?: readonly PresentationSessionFont[];
    fallbackFonts?: readonly PresentationSessionFont[];
    wasm?: ArrayBuffer | WebAssembly.Module;
    /** @internal */
    fontCdn?: FontCdnConfiguration;
}
/**
 * Slide metadata without layout; indices are zero-based.
 * @experimental
 */
export interface PresentationSlideSummary {
    id: string;
    index: number;
    name: string | null;
    layoutPartPath: string | null;
    /** The slideshow skips it. */
    hidden?: boolean;
    /** The section it is in. */
    sectionId?: string;
    /** Its own background; absent when it shows its layout's or master's. */
    background?: SlideBackgroundSummary;
    /** Its transition; absent without one. */
    transition?: SlideTransition;
    /** How many effects it plays; absent without any. */
    animations?: number;
    /** Changes whenever its effects or the shapes inside its animated groups change; absent without effects. */
    animationsStamp?: string;
    /** How many comment threads it has, resolved ones included; absent without any. */
    comments?: number;
    /** Changes whenever a comment or reply on it changes; absent without any. */
    commentsStamp?: string;
}
export interface PresentationSlideLayoutSummary {
    partPath: string;
    name: string | null;
    layoutType: string | null;
    masterPartPath?: string | null;
}
/**
 * Presentation projection; version counts applied batches and size is in EMU.
 * @experimental
 */
export type PresentationSessionState = Omit<SessionState, 'stage'> & {
    format: 'pptx';
    stage: 'preview' | 'ready' | 'failed';
    slides: PresentationSlideSummary[];
    size: {
        width: number;
        height: number;
    };
};
/**
 * Presentation change notifications after applied batches.
 * @experimental
 */
export interface PresentationSessionEvents {
    changed: {
        version: number;
        dirty: boolean;
    };
}
/**
 * Presentation RPC methods; engine version tokens remain strings.
 * @experimental
 */
export type PresentationSessionMethods = {
    open(bytes: ArrayBuffer, options?: PresentationSessionOpenOptions): PresentationSessionState;
    version(): string;
    readContent(request?: PptxReadRequest): PptxReadResult;
    findText(request: PptxFindRequest): PptxFindResult;
    validateEdits(request: PptxEditRequest): PptxValidationResult;
    applyEdits(request: PptxEditRequest): PptxEditResult;
    frame(slideIndex: number): PresentationWireFrame;
    slides(): PresentationSlideSummary[];
    slideSize(): {
        width: number;
        height: number;
    };
    save(): ArrayBuffer;
    /** Draws a slide as PNG bytes in the session's engine, with the faces it measured with. */
    renderPng(target: PptxPngTarget, options?: PresentationPngOptions): ArrayBuffer;
    dispose(): void;
};
/** Exhaustive RPC names used by the session client. */
export declare const PRESENTATION_SESSION_METHODS: {
    open: true;
    version: true;
    readContent: true;
    findText: true;
    validateEdits: true;
    applyEdits: true;
    frame: true;
    slides: true;
    slideSize: true;
    save: true;
    renderPng: true;
    dispose: true;
};
/** Non-reorderable policies preserve call order across all lanes. */
export declare const PRESENTATION_SESSION_POLICIES: MethodPolicies<PresentationSessionMethods>;

// ---- session/peerHydrationError.d.ts ----
export declare class PptxPeerHydrationError extends Error {
    readonly code: string;
    readonly cause?: unknown | undefined;
    readonly refusal: {
        code: string;
    };
    constructor(code: string, message: string, cause?: unknown | undefined);
}
export declare class PptxPeerNotReadyError extends Error {
    readonly code = "peer-not-ready";
    constructor();
}
export declare class PptxWorkerEditorFailedError extends Error {
    readonly cause: unknown;
    readonly code = "editor-failed";
    constructor(cause: unknown);
}
export declare class PptxWorkerEditorDisposedError extends Error {
    readonly code = "editor-disposed";
    constructor();
}
export declare class PptxWorkerEditorCollaborationError extends Error {
    readonly code = "collaboration-unavailable";
    constructor();
}

// ---- session/replay.d.ts ----
import type { MethodPolicies } from '../../../../shared/office-session/types';
import type { SessionClient } from '../../../../shared/office-session/client';
import type { PresentationEditorConnection } from './client';
import type { PresentationReplayEnvelope, PresentationReplayOp, PresentationReplayReply } from '../wasm/loader';
import type { PresentationFrame, PresentationSessionOpenOptions, PresentationSessionState, PresentationWireFrame } from './methods';
export type PptxWorkerEditorOperation = PresentationReplayOp;
export type PptxWorkerEditorReply = PresentationReplayReply;
export type PptxWorkerEditorFrame = PresentationFrame & {
    slideId: string;
    sequence: number;
};
export type EditorPosition = {
    version: string;
    sequence: number;
};
export type EditorBaseline = EditorPosition & {
    state: PresentationSessionState;
    hydration: string;
    module: WebAssembly.Module | undefined;
};
export type EditorReplayReply = PresentationReplayReply & {
    projection: PresentationSessionState;
};
export type PresentationEditorMethods = {
    beginEditor(bytes: ArrayBuffer, options: PresentationSessionOpenOptions): EditorBaseline;
    attachPeer(version: string, sequence: number): EditorPosition;
    replay(envelope: PresentationReplayEnvelope): EditorReplayReply;
    flush(sequence: number, version: string): EditorPosition;
    editorFrame(slideId: string): PresentationWireFrame & {
        slideId: string;
        sequence: number;
    };
    editorSave(sequence: number, version: string): ArrayBuffer;
};
export declare const presentationEditorSessionInternals: WeakMap<PresentationEditorConnection, {
    client: SessionClient<PresentationEditorMethods, {}>;
    peerAttached: boolean;
}>;
export declare const PRESENTATION_EDITOR_METHODS: {
    beginEditor: true;
    attachPeer: true;
    replay: true;
    flush: true;
    editorFrame: true;
    editorSave: true;
};
export declare const PRESENTATION_EDITOR_POLICIES: MethodPolicies<PresentationEditorMethods>;
export declare const PRESENTATION_REPLAY_MUTATORS: {
    insertText: true;
    deleteText: true;
    formatText: true;
    setStoryParagraphs: true;
    insertParagraphBreak: true;
    setParagraphAlignment: true;
    setParagraphProperties: true;
    setTextLink: true;
    insertTableRow: true;
    deleteTableRow: true;
    insertTableColumn: true;
    deleteTableColumn: true;
    addTable: true;
    setTableCellFill: true;
    setTableCellBorders: true;
    mergeTableCells: true;
    splitTableCell: true;
    distributeTable: true;
    setTableStyleOptions: true;
    setPictureCrop: true;
    replacePicture: true;
    resetPicture: true;
    setShapeAltText: true;
    setChartData: true;
    applyTheme: true;
    applyBuiltinTheme: true;
    setThemeColor: true;
    setThemeFont: true;
    addMedia: true;
    setMediaOptions: true;
    insertSlide: true;
    duplicateSlide: true;
    deleteSlide: true;
    moveSlide: true;
    setSlideNotes: true;
    setSlideLayout: true;
    addTextBox: true;
    addShape: true;
    addPicture: true;
    removeShape: true;
    moveShape: true;
    resizeShape: true;
    setShapeRect: true;
    setShapeFill: true;
    setShapeStroke: true;
    setShapeAdjust: true;
    setShapeTransforms: true;
    arrangeShapes: true;
    groupShapes: true;
    ungroupShapes: true;
    removeShapes: true;
    duplicateShapes: true;
    addLine: true;
    bringShapeToFront: true;
    sendShapeToBack: true;
    bringShapeForward: true;
    sendShapeBackward: true;
    addComment: true;
    replyToComment: true;
    setCommentStatus: true;
    setCommentPosition: true;
    removeComment: true;
    setCommentFlavor: true;
    propose: true;
    acceptProposal: true;
    rejectProposal: true;
    applyEdits: true;
    addUndoBoundary: true;
    undo: true;
    redo: true;
    setSlideHidden: true;
    setSlideBackground: true;
    addSection: true;
    renameSection: true;
    removeSection: true;
    moveSection: true;
    setSlideSize: true;
    materializeMasters: true;
    setSlideTransition: true;
    addAnimation: true;
    setAnimation: true;
    removeAnimation: true;
    moveAnimation: true;
    setCommentText: true;
    replaceAllText: true;
};
export declare function sameReplayValue(left: unknown, right: unknown): boolean;
export declare function matchingReplayReply(local: PresentationReplayReply, remote: PresentationReplayReply): boolean;

// ---- shared/collaboration-pipe/main.d.ts ----
import { type PipeCursor, type PipeErrorCode, type PipeOp, type PipeOutput, type PipePeer, type PipeProviderOptions } from './protocol';
type Status = 'disconnected' | 'connecting' | 'connected' | 'destroyed';
type TransportEvent = {
    type: 'open';
} | {
    type: 'message';
    data: Uint8Array;
} | {
    type: 'close';
    reason?: string;
} | {
    type: 'error';
    error: unknown;
} | {
    type: 'drain';
};
export interface PipeHostTransport {
    connect(): void | Promise<void>;
    disconnect(): void | Promise<void>;
    send(data: Uint8Array): boolean;
    onEvent(listener: (event: TransportEvent) => void): () => void;
}
/** One provider's line to the worker that runs it. */
export interface CollaborationPipeEndpoint<C = PipeCursor> {
    /** Runs `ops` in the worker, in order after earlier posts; settles once the worker has run them. */
    post(ops: PipeOp<C>[], transfer: ArrayBuffer[]): Promise<unknown>;
    close(): void;
}
/** What a worker replica offers a provider that can run in its worker. */
export interface CollaborationPipeChannel<C = PipeCursor, P = PipePeer> {
    /** `receive` takes the worker's output for this provider; `lost` reports the worker is gone for it. */
    open(receive: (out: readonly PipeOutput<P>[]) => void, lost: (reason: string) => void): CollaborationPipeEndpoint<C>;
}
export interface PipedCollaborationOptions<E, P = PipePeer> {
    worker: PipeProviderOptions;
    maxPendingBytes: number;
    hasUser: boolean;
    /** Moves a worker peer's timestamps onto this context's clock; omitted when they are wall-clock times. */
    rebasePeer?(peer: P, offset: number): P;
    makeError(code: PipeErrorCode, message: string, cause?: unknown): E;
    /** `cause` itself when it already is an `E`, else a new `E` with `context` and the cause's message. */
    normalize(code: PipeErrorCode, context: string, cause: unknown): E;
}
/**
 * The main-thread side of a provider whose protocol runs in the document worker. It owns the host transport's
 * lifecycle as a provider does, forwards the transport's events with frame bytes untouched, one post per burst,
 * and sends what the worker answers. Worker output older than main's latest lifecycle call is dropped.
 */
export declare class PipedCollaboration<E extends Error, C = PipeCursor, P = PipePeer> {
    private readonly transport;
    private readonly options;
    private readonly endpoint;
    private readonly statusListeners;
    private readonly errorListeners;
    private readonly peerListeners;
    private nextListenerId;
    private connectionStatus;
    private isSynced;
    private peerList;
    private seq;
    /** The op of main's latest lifecycle call; older worker output describes a connection main has left. */
    private floor;
    /** The op of the transport's latest open or close; sends, status and peers from before it describe a connection the host ended. */
    private sendFloor;
    /** Received frame bytes queued or in flight to the worker. */
    private inboundBytes;
    private flushingFrames;
    private queue;
    private posting;
    private flushQueued;
    private heldTimer;
    /** The queue holds an op that should not wait for held updates. */
    private urgent;
    private unsubscribeTransport;
    private subscription;
    private wantsConnection;
    private connectAttempt;
    private leaveFrame;
    private readonly pendingFrames;
    private queuedBytes;
    private isDestroyed;
    private closed;
    constructor(channel: CollaborationPipeChannel<C, P>, transport: PipeHostTransport, options: PipedCollaborationOptions<E, P>);
    get status(): Status;
    get synced(): boolean;
    get pendingBytes(): number;
    get peers(): readonly P[];
    setCursor(cursor: C | null, broadcast: boolean): void;
    onPeers(listener: (peers: readonly P[]) => void): () => void;
    onStatus(listener: (change: {
        status: Status;
        synced: boolean;
    }) => void): () => void;
    onError(listener: (error: E) => void): () => void;
    connect(): void;
    disconnect(): void;
    destroy(): void;
    private transportError;
    /** Leaves the connection main holds: drops the subscription, disconnects, clears queued bytes and peers. */
    private release;
    /** Fails main's connection with `error`, and the worker's with it. */
    private fail;
    private sendLeave;
    private enqueue;
    private schedule;
    private flush;
    private forward;
    private receive;
    private send;
    private queueFrame;
    private flushPending;
    private clearQueue;
    /**
     * The worker no longer runs this provider. Hands the host transport back at once; reports the loss a task later,
     * so a host that destroys the provider on `onReplica(null)` hears nothing.
     */
    private lose;
    private close;
    private clearPeers;
    private setStatus;
    private emitPeers;
    private report;
}
export {};

// ---- shared/collaboration-pipe/protocol.d.ts ----
/**
 * Wire format between a main-thread collaboration facade and the provider its document worker runs.
 * Main owns the host transport's lifecycle and forwards its bytes untouched; the worker runs the protocol and
 * answers with frames to send, state and the transport calls its own failures need.
 */
export type PipeErrorCode = 'backpressure' | 'protocol' | 'replica' | 'transport';
export interface PipeError {
    code: PipeErrorCode;
    message: string;
}
export interface PipeUser {
    name: string;
    color?: string;
}
export interface PipeProviderOptions {
    maxFrameBytes?: number;
    maxMessagesPerFrame?: number;
    syncChunkBytes?: number;
    maxSyncBytes?: number;
    user?: PipeUser;
}
/** The docx cursor; the default cursor type `C` of the pipe types. */
export interface PipeCursor {
    story: string;
    anchor: Uint8Array;
    head: Uint8Array;
}
export type PipeTransportEvent = {
    type: 'open';
} | {
    type: 'message';
    data: ArrayBuffer;
} | {
    type: 'close';
    reason?: string;
};
/**
 * Main to worker, in order; `seq` increases. `connect`, `disconnect`, `destroy` and `fail` replay what main already
 * did to the host transport, so the worker sends nothing and asks for no transport call while it runs them.
 */
export type PipeOp<C = PipeCursor> = {
    op: 'create';
    seq: number;
    options: PipeProviderOptions;
} | {
    op: 'connect';
    seq: number;
} | {
    op: 'disconnect';
    seq: number;
} | {
    op: 'destroy';
    seq: number;
} | {
    op: 'fail';
    seq: number;
    error: PipeError;
} | {
    op: 'cursor';
    seq: number;
    cursor: C | null;
    broadcast: boolean;
} | {
    op: 'event';
    seq: number;
    event: PipeTransportEvent;
};
/** The docx peer; the default peer type `P` of the pipe types. */
export interface PipePeer {
    clientId: number;
    clock: number;
    user: {
        name: string;
        color: string;
    };
    cursor: PipeCursor | null;
    lastSeenAt: number;
    cursorMovedAt: number;
    inferredCursor: {
        clientId: number;
        story: string;
        paraId: string;
        endOffset: number;
    } | null;
}
/**
 * Worker to main, in order. `through` is the last op the worker had run; main drops output older than its own
 * latest lifecycle call.
 */
export type PipeOutput<P = PipePeer> = {
    do: 'unsubscribe';
    through: number;
} | {
    do: 'disconnect';
    through: number;
} | {
    do: 'send';
    data: ArrayBuffer;
    through: number;
}
/** The awareness leave main sends when the host disconnects first; null while there is none to send. */
 | {
    do: 'leave';
    data: ArrayBuffer | null;
    through: number;
} | {
    do: 'status';
    status: 'disconnected' | 'connecting' | 'connected' | 'destroyed';
    synced: boolean;
    through: number;
} | {
    do: 'peers';
    peers: P[];
    timeOrigin: number;
    through: number;
} | {
    do: 'error';
    error: PipeError;
    through: number;
}
/** The worker has no provider under this id. */
 | {
    do: 'lost';
};
export interface PipeOutputBatch<P = PipePeer> {
    provider: number;
    out: PipeOutput<P>[];
}
export interface PipeCommandPayload<C = PipeCursor> {
    provider: number;
    ops: PipeOp<C>[];
}
export interface PipePayloadShape {
    /** Checks a non-null cursor; its byte fields stay within `maxFrameBytes`. */
    validCursor(cursor: unknown, maxFrameBytes: number): boolean;
    /** The keys a `create` op's options may carry. */
    optionKeys: ReadonlySet<string>;
}
/** Buffers a pipe payload holds, for transfer. */
export declare function pipeOpBuffers<C>(ops: readonly PipeOp<C>[]): ArrayBuffer[];
export declare function ownedBuffer(bytes: Uint8Array): ArrayBuffer;
export declare const PIPE_OPTION_KEYS: ReadonlySet<string>;
/** The docx cursor check. */
export declare function validPipeCursor(cursor: unknown, maxFrameBytes: number): boolean;
/** Shape check for a pipe command payload; frames past `maxFrameBytes` fail it. */
export declare function validPipePayload<C = PipeCursor>(payload: unknown, maxFrameBytes: number, shape: PipePayloadShape): payload is PipeCommandPayload<C>;
/** Epoch time of this context's provider clock zero: performance.now() when present, else Date.now(). */
export declare function clockOrigin(): number;

// ---- shared/fontFaceRequest.d.ts ----
/** A font face that text needs and the editor does not have. */
export interface FontFaceRequest {
    family: string;
    bold: boolean;
    italic: boolean;
}
/** Returns the requested face's bytes, or null to fall back to the editor's own faces. */
export type FontFaceLoader = (request: FontFaceRequest) => Promise<ArrayBuffer | null>;

// ---- shared/host-contracts/edits.d.ts ----
/**
 * Result envelopes shared by the formats' host edit APIs. Targets, steps, receipts and failure
 * codes stay format-owned; these shapes only fix how every format reports success and refusal.
 */
/** Why a host operation was refused, as data. The document is unchanged. */
export interface OperationFailure<Code extends string, Target> {
    code: Code;
    /** The request step that failed, when one did. */
    stepIndex?: number;
    /** The earlier step an `overlapping-steps` failure conflicts with. */
    conflictingStepIndex?: number;
    /** The failing step's target as requested or resolved. */
    target?: Target;
    message: string;
}
/** A policy refusal carrying the version the document is still at. */
export interface OperationRefusal<Failure> {
    ok: false;
    version: string;
    failure: Failure;
}
/**
 * An accepted edit request. `applied` is false when every step was a no-op; the version then
 * stays `baseVersion` and no history or change notification was produced.
 */
export interface EditSuccess<Receipt> {
    ok: true;
    baseVersion: string;
    version: string;
    applied: boolean;
    /** One receipt per request step, in request order. */
    receipts: Receipt[];
}
/** A validated edit request. Validation reserves nothing and cannot be committed later. */
export interface ValidationSuccess<Preview> {
    ok: true;
    baseVersion: string;
    wouldApply: boolean;
    previews: Preview[];
}

// ---- shared/host-contracts/exports.d.ts ----
/**
 * Shapes shared by the formats' read-only structured exports. Content trees, anchors, story or
 * sheet selectors, diagnostic codes and limits stay format-owned; these only fix how every format
 * reports diagnostics, truncation and Markdown markers.
 */
export type ExportSeverity = 'info' | 'warning' | 'error';
/** Something an export omitted or could not represent, anchored where it applies. */
export interface ExportDiagnostic<Code extends string, Anchor> {
    code: Code;
    severity: ExportSeverity;
    anchor: Anchor | null;
    message: string;
}
/** Whether an export stopped at its limits before the end of the content. */
export interface ExportCompletion {
    truncated: boolean;
}
/** A Markdown marker comment and the anchor of the content it precedes. */
export interface MarkdownAnchor<Anchor> {
    marker: string;
    anchor: Anchor;
}

// ---- shared/office-session/client.d.ts ----
import { type HostMessage } from './protocol';
import type { SessionTransport } from './transport';
import { SessionFailure, type Promisified, type SessionEvents, type SessionMethods } from './types';
export declare const OFFICE_SESSION_SILENCE_MS = 60000;
/**
 * Starts fetching the worker's engine on this side while the worker boots, so the download overlaps the worker's own
 * startup, and hands the response body over once the worker accepts it (no wasm on this thread). The body goes as a
 * transferred stream, or as bytes where streams cannot be transferred. A worker from before this handoff never
 * accepts: it compiles on its own and the body is cancelled when it advertises its module. The worker keeps its own
 * path off http(s) and without fetch, and after a failed fetch, so it reports the same errors as before. Returns an
 * abort for a session disposed mid-download.
 * @internal
 */
export declare function supplyWasmFetch(transport: SessionTransport, url: URL): () => void;
export declare function requestWasmCompile(transport: SessionTransport): void;
export interface SessionClientOptions<M extends SessionMethods> {
    methods: {
        readonly [K in keyof M]-?: true;
    };
    silenceMs?: number;
    now?(): number;
    timer?(callback: () => void, ms: number): () => void;
    onWasmModule?(url: string, module: WebAssembly.Module): void;
    onWasmModuleMessage?(message: Extract<HostMessage, {
        kind: 'wasm-module';
    }>): void;
}
export interface SessionClient<M extends SessionMethods, E extends SessionEvents> {
    readonly call: Promisified<M>;
    callWithTransfer<K extends keyof M & string>(method: K, args: Parameters<M[K]>, transfer: Transferable[]): Promise<Awaited<ReturnType<M[K]>>>;
    on<K extends keyof E & string>(name: K, listener: (payload: E[K]) => void): () => void;
    onFailure(listener: (failure: SessionFailure) => void): () => void;
    readonly failure: SessionFailure | undefined;
    dispose(): Promise<void>;
}
/** Creates a typed client over an existing transport. */
export declare function createSessionClient<M extends SessionMethods, E extends SessionEvents>(transport: SessionTransport, options: SessionClientOptions<M>): SessionClient<M, E>;

// ---- shared/office-session/commands/spec.d.ts ----
import { type TransferResult } from '../protocol';
import type { CommandTicket, EditSession, SubmitOptions } from './types';
/** @internal */
export type BaseRefusal = 'read-only' | 'stale' | 'superseded' | 'not-ready' | 'busy' | 'disposed' | 'invalid-payload' | 'unsupported' | 'dependency-refused' | 'unknown-outcome';
/** @internal */
export declare const BASE_REFUSALS: readonly BaseRefusal[];
/** @internal */
export type Refusal<F extends string = never> = {
    code: BaseRefusal | F;
    detail?: string;
};
/** @internal */
export type Dependency = 'doc' | 'selection' | 'layout';
/** @internal Worker state at the read boundary. */
export type At = {
    incarnation: number;
    epoch: number;
    throughSeq: number;
    doc: number;
    selection: number;
    layout: number;
};
/** @internal */
export type Read<R, F extends string = never> = {
    ok: true;
    value: R;
    at: At;
} | {
    ok: false;
    refusal: Refusal<F>;
};
/** @internal */
export type Admission = 'view' | 'local-write' | 'remote-update' | 'mode';
declare const payloadType: unique symbol;
declare const queryType: unique symbol;
declare const REFUSAL: unique symbol;
/** @internal Use `satisfies Record<Kind, CommandSpec>` for exhaustive command kinds. */
export interface CommandSpec<P = unknown, F extends string = string> {
    readonly admission: Admission;
    readonly refusals: readonly F[];
    readonly validate?: (payload: unknown) => payload is P;
    readonly [payloadType]?: P;
}
/** @internal */
export type StaleMode = 'answer-at-fence' | {
    readonly reject: readonly Dependency[];
};
/** @internal */
export interface QuerySpec<A extends unknown[] = unknown[], R = unknown, F extends string = string> {
    readonly stale: StaleMode;
    readonly refusals: readonly F[];
    readonly [queryType]?: (...args: A) => R;
}
/** @internal */
export declare function command<P>(): <const F extends string = never, const X extends object = {}>(spec: {
    admission: Admission;
    refusals?: readonly F[];
    validate?(payload: unknown): payload is P;
} & X) => CommandSpec<P, F> & X;
/** @internal */
export declare function query<A extends unknown[], R>(): <const F extends string = never, const X extends object = {}>(spec: {
    stale: StaleMode;
    refusals?: readonly F[];
} & X) => QuerySpec<A, R, F> & X;
/** @internal */
export type CommandTable = Record<string, CommandSpec<any, string>>;
/** @internal */
export type QueryTable = Record<string, QuerySpec<any[], any, string>>;
/** @internal */
export type PayloadOf<S> = S extends CommandSpec<infer P, any> ? P : never;
/** @internal */
export type ArgsOf<S> = S extends QuerySpec<infer A, any, any> ? A : never;
/** @internal */
export type ResultOf<S> = S extends QuerySpec<any, infer R, any> ? R : never;
/** @internal */
export type RefusalOf<S> = S extends {
    readonly refusals: readonly (infer F extends string)[];
} ? F : never;
/** @internal */
export type CommandPayload<C extends CommandTable> = PayloadOf<C[keyof C]>;
/** @internal */
export interface RefusalResult<F extends string> {
    readonly [REFUSAL]: true;
    readonly refusal: Refusal<F>;
}
/** @internal */
export type QueryResult<R, F extends string> = R | TransferResult<R> | RefusalResult<F>;
/** @internal `satisfies QueryTable` preserves kinds for exhaustive `QueryHandlers<typeof table>`. */
export type QueryHandlers<Q extends QueryTable> = {
    [K in keyof Q]: (args: string extends keyof Q ? any : ArgsOf<Q[K]>, context: unknown) => QueryResult<ResultOf<Q[K]>, RefusalOf<Q[K]>> | Promise<QueryResult<ResultOf<Q[K]>, RefusalOf<Q[K]>>>;
};
/** @internal */
export declare function refuse<const F extends string>(code: BaseRefusal | F, detail?: string): RefusalResult<F>;
/** @internal */
export declare function isRefusalResult(value: unknown): value is RefusalResult<string>;
/** @internal Edge validation for unknown kinds and payloads. */
export declare function checkCommand<C extends CommandTable>(table: C, kind: string, payload: unknown): Refusal | undefined;
/** @internal */
export type QueryFence = {
    session: string;
    incarnation: number;
    epoch: number;
    afterSeq: number;
};
/** @internal */
export type QueryReply = Read<unknown, string>;
/** @internal */
export type QueryMethods = {
    query(fence: QueryFence, kind: string, args: unknown[]): QueryReply;
};
/** @internal */
export declare function isQueryReply(value: unknown): value is QueryReply;
/** @internal */
export type HoldReason = 'composition' | 'draft' | 'gesture' | 'mode';
/** @internal */
export interface Hold {
    readonly reason: HoldReason;
    readonly released: boolean;
    release(): void;
}
/** @internal */
export type ReadOptions = {
    within?: Hold;
    signal?: AbortSignal;
};
/** @internal */
export type SessionStage = 'ready' | 'recovering' | 'failed' | 'disposed';
/** @internal */
export interface SessionReads<Q extends QueryTable> {
    read<K extends keyof Q & string>(kind: K, args: ArgsOf<Q[K]>, options?: ReadOptions): Promise<Read<ResultOf<Q[K]>, RefusalOf<Q[K]>>>;
    hold(reason: HoldReason, options?: {
        signal?: AbortSignal;
    }): Hold;
    readonly stage: SessionStage;
}
/** @internal */
export type WorkerEditSession<P, S, E, X, Q extends QueryTable = {}> = EditSession<P, S, E, X> & SessionReads<Q>;
/** @internal Per-kind payload view of the same session object. */
export type CommandSession<C extends CommandTable, S, E, X, Q extends QueryTable = {}> = Omit<WorkerEditSession<CommandPayload<C>, S, E, X, Q>, 'submit'> & {
    submit<K extends keyof C & string>(kind: K, payload: PayloadOf<C[K]>, options?: SubmitOptions<X>): CommandTicket;
};
export {};

// ---- shared/office-session/commands/types.d.ts ----
import { type DeferredReply, type TransferResult } from '../protocol';
import type { MethodPolicy, SessionFailure } from '../types';
import type { CommandTable, QueryFence, QueryHandlers, QueryReply, QueryTable, WorkerEditSession } from './spec';
/** @internal Reply error name for an indeterminate command outcome. */
export declare const COMMAND_OUTCOME_UNKNOWN = "CommandOutcomeUnknown";
/** @internal Shared refusal and cancellation reasons; formats may supply other strings. */
export type CommandRefusalReason = 'stale-epoch' | 'stale-incarnation' | 'wrong-session' | 'stale-version' | 'dependency-refused' | 'unknown-outcome' | 'disposed';
/** @internal Error data preserved by the existing RPC reply protocol. */
export type CommandOutcomeUnknownError = Error & {
    name: typeof COMMAND_OUTCOME_UNKNOWN;
    refusal: {
        seq: number;
    };
};
/** @internal Command with a confirmed basis and a sequence assigned at send time. */
export type CommandEnvelope<P> = {
    session: string;
    incarnation: number;
    seq: number;
    basis: {
        epoch: number;
        version: number;
    };
    afterSeq?: number;
    expectVersion?: boolean;
    kind: string;
    payload: P;
    inputTime?: number;
    lastInputTime?: number;
    group?: string;
    replay?: true;
};
/** @internal Settled worker outcome for one command sequence. */
export type CommandOutcome = {
    seq: number;
    status: 'applied' | 'noop' | 'refused' | 'cancelled' | 'duplicate';
    reason?: string;
    committed?: false;
    affectedSeqs?: number[];
};
/** @internal Full or incremental frame identified by command coverage and revision. */
export type FrameEnvelope<F> = {
    coversThroughSeq: number;
    revision: number;
    baseRevision?: number;
    payload: F;
};
/** @internal Acknowledgement with authoritative state and an optional covering frame. */
export type CommandAck<S, E, F> = {
    session: string;
    incarnation: number;
    epoch: number;
    throughSeq: number;
    version: number;
    outcomes: CommandOutcome[];
    selection?: S;
    cause?: 'remote';
    editState?: E;
    frame?: FrameEnvelope<F>;
    revisions?: {
        selection: number;
        layout: number;
    };
};
/** @internal Snapshot captured at a settled command boundary. */
export type Checkpoint = {
    state: Uint8Array;
    epoch: number;
    version: number;
    throughSeq: number;
};
/** @internal Methods registered on the existing session RPC. */
export type CommandMethods<P, S, E, F> = {
    edit(envelope: CommandEnvelope<P>): CommandAck<S, E, F>;
    checkpoint(): Checkpoint;
};
/** @internal Local outcome; unsent cancellations have no sequence. */
export type TicketOutcome = Omit<CommandOutcome, 'seq'> & {
    seq?: number;
};
/** @internal Non-rejecting presentation settlement for tickets and coverage waiters. */
export type PresentationStatus = 'presented' | 'dropped';
/** @internal Immediate local identity with a live send-time sequence getter. */
export type CommandTicket = {
    readonly id: number;
    readonly seq: number | undefined;
    readonly ack: Promise<TicketOutcome>;
    readonly presented: Promise<PresentationStatus>;
};
/** @internal Main-side command lane, distinct from resident scheduler lanes. */
export type CommandLane = 'input' | 'collab' | 'background';
/** @internal Submission metadata, causal ticket dependency, and optional local echo. */
export type SubmitOptions<X> = {
    lane?: CommandLane;
    after?: CommandTicket;
    /** Keep this command unsent until its dependency settles. */
    waitForAfter?: boolean;
    expectVersion?: boolean;
    inputTime?: number;
    lastInputTime?: number;
    group?: string;
    coalesceKey?: string;
    fence?: boolean;
    echo?: X;
};
/** @internal Unsent command accepted by the outbox and coalescing hook. */
export type CommandDraft<P, X> = {
    kind: string;
    payload: P;
    options: SubmitOptions<X>;
};
/** @internal Format-owned echo associated with a local ticket and optional sent sequence. */
export type EchoEntry<X> = {
    ticket: CommandTicket;
    seq?: number;
    value: X;
};
/** @internal Synchronous painters; present installs, retires, and redraws atomically. */
export type EchoHooks<X, F> = {
    paint(pending: readonly EchoEntry<X>[]): void;
    drop(entries: readonly EchoEntry<X>[], reason: string): void;
    present(frame: FrameEnvelope<F>, retired: readonly EchoEntry<X>[], remaining: readonly EchoEntry<X>[]): void | boolean;
};
/** @internal Painter timing within one synchronous submit, acknowledgement, or frame event. */
export type EchoOverrunSample = {
    hook: keyof EchoHooks<unknown, unknown>;
    elapsedMs: number;
    eventTotalMs: number;
};
/** @internal Latest confirmed worker state and installed frame coverage. */
export type EditSessionState<S, E> = {
    epoch: number;
    version: number;
    throughSeq: number;
    presentedThroughSeq: number;
    selection: S | undefined;
    selectionCause?: 'remote';
    editState: E | undefined;
};
/** @internal Shared asynchronous editor contract for worker and legacy backends. */
export interface EditSession<P, S, E, X> {
    readonly backend: 'worker' | 'legacy-sync' | 'legacy-in-thread';
    readonly state: EditSessionState<S, E>;
    submit(kind: string, payload: P, options?: SubmitOptions<X>): CommandTicket;
    attachEcho?(tickets: readonly CommandTicket[], preview: (draft: CommandDraft<P, X>, originalIntentCount: number) => X | undefined): boolean;
    whenPresented(seq: number): Promise<PresentationStatus>;
    subscribe(listener: (state: EditSessionState<S, E>) => void): () => void;
    flush(): Promise<void>;
    dispose(): Promise<void>;
}
/** @internal Initial acknowledgement and structural subset of the existing RPC client. */
export type CommandConnection<P, S, E, F> = {
    initial: CommandAck<S, E, F>;
    client: {
        readonly call: {
            edit(envelope: CommandEnvelope<P>): Promise<CommandAck<S, E, F>>;
            checkpoint(): Promise<Checkpoint>;
            /** @internal Posts queries after all edits previously handed to this connection. */
            query?(fence: QueryFence, kind: string, args: unknown[]): Promise<QueryReply>;
        };
        readonly failure: SessionFailure | undefined;
        onFailure(listener: (failure: SessionFailure) => void): () => void;
        /** @internal Subscribes to frames posted by this connection's worker. */
        onFrame?(listener: (frame: FrameEnvelope<F>) => void): () => void;
        onAck?(listener: (ack: CommandAck<S, E, F>) => void): () => void;
        dispose(): Promise<void>;
    };
};
/** @internal Confirmed basis and live version provided for format-owned rebasing. */
export type ApplyContext = {
    basis: CommandEnvelope<unknown>['basis'];
    currentVersion: number;
    replayPreviouslyApplied: boolean;
};
/** @internal Format apply result; noop, refusal, cancellation, and applied with committed: false must preserve the version. */
export type ApplyResult<S, E> = {
    status: 'applied';
    committed?: false;
    selection?: S;
    editState?: E;
} | {
    status: 'noop';
    selection?: S;
    editState?: E;
} | {
    status: 'cancelled';
    reason?: string;
    selection?: S;
    editState?: E;
} | {
    status: 'refused';
    reason: string;
    selection?: S;
    editState?: E;
    affectedSeqs?: number[];
};
/** @internal Worker identity, replay ledger, version access, and format hooks. */
export type CommandHostOptions<P, S, E, F> = {
    session: string;
    incarnation: number;
    epoch: number;
    throughSeq?: number;
    retainedOutcomes?: number;
    /** @internal Refuses pruned duplicates with this reason; absent preserves duplicate outcomes. */
    prunedDuplicateReason?: string;
    refusedSeqs?: readonly number[];
    replayAppliedSeqs?: readonly number[];
    commands?: CommandTable;
    queries?: {
        specs: QueryTable;
        handlers: QueryHandlers<QueryTable>;
    };
    readOnly?(): boolean;
    layoutRevision?(): number;
    checkRefusals?: boolean;
    selectionEquals?(previous: S | undefined, next: S | undefined): boolean;
    editStateEquals?(previous: E | undefined, next: E | undefined): boolean;
    getVersion(): number;
    apply(envelope: CommandEnvelope<P>, context: ApplyContext): ApplyResult<S, E> | Promise<ApplyResult<S, E>>;
    deferFrame?(envelope: CommandEnvelope<P>, result: ApplyResult<S, E>): boolean;
    frame(input: {
        coversThroughSeq: number;
        version: number;
    }): FrameEnvelope<F> | TransferResult<FrameEnvelope<F>> | undefined | Promise<FrameEnvelope<F> | TransferResult<FrameEnvelope<F>> | undefined>;
    snapshot(): Uint8Array | Promise<Uint8Array>;
};
/** @internal Edit and checkpoint handlers with admission-time scheduler policies. */
export interface CommandHost<P, S, E, F> {
    handler(context: unknown, envelope: CommandEnvelope<P>): Promise<CommandAck<S, E, F> | TransferResult<CommandAck<S, E, F>>>;
    policy(envelope: CommandEnvelope<P>): MethodPolicy;
    checkpoint(context: unknown): Promise<Checkpoint | TransferResult<Checkpoint>>;
    checkpointPolicy(): MethodPolicy;
    query?(context: unknown, fence: QueryFence, kind: string, args: unknown[]): Promise<QueryReply | TransferResult<QueryReply>> | DeferredReply<QueryReply>;
    queryPolicy?(fence: QueryFence, kind: string, args: unknown[]): MethodPolicy;
    revise?(change?: {
        selection?: S;
        editState?: E;
    }): CommandAck<S, E, F> | undefined;
    /** @internal Builds a frame at a command boundary after admitted edits. */
    frame(): Promise<FrameEnvelope<F> | TransferResult<FrameEnvelope<F>>>;
}
/** @internal Factory contract implemented by host.ts. */
export type CreateCommandHost = <P, S, E, F>(options: CommandHostOptions<P, S, E, F>) => Required<CommandHost<P, S, E, F>>;
/** @internal Queued merged draft and all tickets sharing its eventual sequence and outcome. */
export type OutboxEntry<P, X> = {
    readonly id: number;
    readonly draft: CommandDraft<P, X>;
    readonly tickets: readonly CommandTicket[];
};
/** @internal Pure outbox coalescing and input fairness configuration. */
export type OutboxOptions<P, X> = {
    coalesce?(prev: CommandDraft<P, X>, next: CommandDraft<P, X>): CommandDraft<P, X> | undefined;
    inputBurstCap?: number;
};
/** @internal Unsent queue; takeNext removes an eligible entry subject to dependencies and fences. */
export interface Outbox<P, X> {
    readonly size: number;
    readonly entries: readonly OutboxEntry<P, X>[];
    enqueue(draft: CommandDraft<P, X>, ticket: CommandTicket): OutboxEntry<P, X>;
    takeNext(eligible: (entry: OutboxEntry<P, X>) => boolean, hold?: (entry: OutboxEntry<P, X>) => boolean): OutboxEntry<P, X> | undefined;
    remove(predicate: (entry: OutboxEntry<P, X>) => boolean): readonly OutboxEntry<P, X>[];
    clear(): readonly OutboxEntry<P, X>[];
}
/** @internal Factory contract implemented by outbox.ts; never assigns command sequences. */
export type CreateOutbox = <P, X>(options: OutboxOptions<P, X>) => Outbox<P, X>;
/** @internal Result of synchronously reconciling a candidate frame. */
export type FrameDisposition = 'presented' | 'stale' | 'base-mismatch';
/** @internal Pure presenter hooks, echo bound, and injectable painter clock. */
export type PresenterOptions<X, F> = {
    echo?: EchoHooks<X, F>;
    /** @internal Releases rejected frame resources; accepted frames belong to the painter. */
    discardFrame?(frame: FrameEnvelope<F>): void;
    sameCoverageFrames?: boolean;
    /** @internal Commits presentation only after the echo hook accepts it; off by default. */
    transactionalPresentation?: boolean;
    /** @internal Handles echo capacity overflow; defaults to declining new entries. */
    echoOverflow?: 'decline' | 'evict-oldest';
    maxEchoEntries?: number;
    now?(): number;
    requestFullFrame(): void;
    onEchoOverrun?(sample: EchoOverrunSample): void;
};
/** @internal Coverage and echo reconciler; reset invalidates coverage while retaining echo and waiters. */
export interface Presenter<X, F> {
    readonly presentedThroughSeq: number;
    readonly revision: number | undefined;
    readonly pending: readonly EchoEntry<X>[];
    event<T>(callback: () => T): T;
    add(entry: EchoEntry<X>): boolean;
    attach(entries: readonly EchoEntry<X>[]): boolean;
    replace(tickets: readonly CommandTicket[], entry?: EchoEntry<X>): void;
    drop(tickets: readonly CommandTicket[], reason: string): void;
    present(frame: FrameEnvelope<F>): FrameDisposition;
    whenPresented(seq: number): Promise<PresentationStatus>;
    reset(): void;
    dispose(): void;
}
/** @internal Factory contract implemented by presenter.ts. */
export type CreatePresenter = <X, F>(options: PresenterOptions<X, F>) => Presenter<X, F>;
/** @internal Recovery progress, replay divergence, and format history reset signal. */
export type RecoveryEvent = {
    phase: 'recovering' | 'recovered' | 'diverged' | 'failed';
    incarnation: number;
    attempt: number;
    diverged: number[];
    historyReset: boolean;
    failure?: SessionFailure;
};
/** @internal Format reopen and checkpoint hooks used by main-side recovery. */
export type RecoveryHooks<O, P, S, E, F> = {
    reopen(input: {
        source: O;
        checkpoint?: Checkpoint;
        session: string;
        incarnation: number;
        epoch: number;
        refusedSeqs: readonly number[];
        replayAppliedSeqs: readonly number[];
    }): Promise<CommandConnection<P, S, E, F>>;
    checkpoint?(connection: CommandConnection<P, S, E, F>): Promise<Checkpoint>;
    onRecovery?(event: RecoveryEvent): void;
};
/** @internal Worker-backed session limits, recovery, reconciliation, and injected scheduling. */
export type WorkerEditSessionOptions<O, P, S, E, F, X, Q extends QueryTable = {}> = {
    source: O;
    connection: CommandConnection<P, S, E, F>;
    queries?: Q;
    holdTimeoutMs?: number;
    timer?(callback: () => void, ms: number): () => void;
    recovery: RecoveryHooks<O, P, S, E, F>;
    echo?: EchoHooks<X, F>;
    /** @internal Releases rejected frame resources; accepted frames belong to the painter. */
    discardFrame?(frame: FrameEnvelope<F>): void;
    sameCoverageFrames?: boolean;
    /** @internal Commits presentation only after the echo hook accepts it; off by default. */
    transactionalPresentation?: boolean;
    /** @internal Handles echo capacity overflow; defaults to declining new entries. */
    echoOverflow?: 'decline' | 'evict-oldest';
    coalesce?(prev: CommandDraft<P, X>, next: CommandDraft<P, X>): CommandDraft<P, X> | undefined;
    /** @internal Keeps a matching draft queued while the matching command it follows is in flight, so a burst coalesces into one send. */
    holdForCoalescing?(draft: CommandDraft<P, X>): boolean;
    requestFullFrame(connection: CommandConnection<P, S, E, F>): Promise<CommandAck<S, E, F>>;
    maxInFlight?: number;
    inputBurstCap?: number;
    maxEchoEntries?: number;
    maxRecoveryAttempts?: number;
    checkpointPolicy?(stats: {
        applied: number;
        bytes: number;
    }): boolean;
    commandBytes?(envelope: CommandEnvelope<P>): number;
    /** @internal May share caller data only with a transport that copies before returning. */
    copyCommandForDispatch?(envelope: CommandEnvelope<P>): CommandEnvelope<P>;
    now?(): number;
    enqueue?(callback: () => void): void;
    onEchoOverrun?(sample: EchoOverrunSample): void;
    onAck?(ack: CommandAck<S, E, F>): void;
};
/** @internal Factory contract implemented by session.ts. */
export type CreateWorkerEditSession = <O, P, S, E, F, X, Q extends QueryTable = {}>(options: WorkerEditSessionOptions<O, P, S, E, F, X, Q>) => WorkerEditSession<P, S, E, X, Q>;
/** @internal Immediate legacy mutation with host-confirmed rendering and unchanged backend choice. */
export type LegacyEditSessionOptions<P, S, E, X> = {
    backend: 'legacy-sync' | 'legacy-in-thread';
    initial: EditSessionState<S, E>;
    apply(kind: string, payload: P, options?: SubmitOptions<X>): {
        outcome: Omit<CommandOutcome, 'seq'>;
        state: EditSessionState<S, E>;
    };
    render(throughSeq: number, presented: (coversThroughSeq: number) => void): void;
    dispose?(): void | Promise<void>;
};
/** @internal Factory contract implemented by legacy.ts. */
export type CreateLegacyEditSession = <P, S, E, X>(options: LegacyEditSessionOptions<P, S, E, X>) => EditSession<P, S, E, X>;
/** @internal Validates envelope metadata without asserting the format payload type. */
export declare function isCommandEnvelope(value: unknown): value is CommandEnvelope<unknown>;
/** @internal Validates acknowledgement metadata while leaving format-owned values unknown. */
export declare function isCommandAck(value: unknown): value is CommandAck<unknown, unknown, unknown>;
/** @internal Identifies the unknown-outcome reply error and its preserved sequence. */
export declare function isCommandOutcomeUnknownError(value: unknown): value is CommandOutcomeUnknownError;

// ---- shared/office-session/fontCdn.d.ts ----
/** @internal */
export interface FontCdnConfiguration {
    baseUrl: string | false;
    timeoutMs: number;
}
/** @internal */
export declare function getFontCdnConfiguration(): FontCdnConfiguration | undefined;
/** @internal */
export declare function setFontCdnConfiguration(configuration: FontCdnConfiguration | undefined): void;

// ---- shared/office-session/fontDecoder.d.ts ----
export type FontDecoder = (bytes: ArrayBuffer | Uint8Array, options: {
    codec: string;
    dict?: ArrayBuffer | Uint8Array;
    maxOutput?: number;
}) => Promise<{
    font: ArrayBuffer;
    payload?: ArrayBuffer;
}>;
export type FontDecodeResult = Awaited<ReturnType<FontDecoder>>;
export type FontDecoderMethods = {
    decodeFontFace(bytes: ArrayBuffer, options: Parameters<FontDecoder>[1], wasm?: ArrayBuffer | WebAssembly.Module): FontDecodeResult;
};
export declare function rpcFontDecoder(call: (bytes: ArrayBuffer, options: Parameters<FontDecoder>[1], transfer: Transferable[]) => Promise<FontDecodeResult>): FontDecoder;
export declare function fontBytes(bytes: ArrayBuffer | Uint8Array): Uint8Array<ArrayBuffer>;
export declare function copyDecodedFace(face: {
    font: Uint8Array;
    payload?: Uint8Array;
}): FontDecodeResult;

// ---- shared/office-session/host.d.ts ----
import { type TaskExecutor } from './scheduler';
import type { SessionTransport } from './transport';
import { SessionFailure, type MethodHandlers, type MethodPolicies, type SessionEvents, type SessionMethods, type SessionScheduler } from './types';
export interface SessionHostOptions<M extends SessionMethods, C> {
    handlers: MethodHandlers<M, C>;
    policies: MethodPolicies<M>;
    context: C;
    executor?: TaskExecutor;
    onDispose?(): void;
    /** Names a trap's cause, raw or already wrapped by a handler; without one it fails the session as `trap`. */
    trapFailure?(trap: SessionFailure): SessionFailure | undefined;
}
export interface SessionHost<E extends SessionEvents> {
    readonly scheduler: SessionScheduler;
    emit<K extends keyof E & string>(name: K, payload: E[K], transfer?: Transferable[]): void;
    /** Tells the client the running call is still working; safe to call from a long synchronous engine call. */
    progress(): void;
}
/** Runs method handlers serially through the resident scheduler. */
export declare function createSessionHost<M extends SessionMethods, E extends SessionEvents, C>(transport: SessionTransport, options: SessionHostOptions<M, C>): SessionHost<E>;

// ---- shared/office-session/index.d.ts ----
export * from './types';
export * from './protocol';
export * from './transport';
export * from './client';
export * from './host';
export * from './scheduler';

// ---- shared/office-session/protocol.d.ts ----
import type { SessionFailureCode } from './types';
export type ClientMessage = {
    protocol: 1;
    kind: 'wasm-compile';
    /** The client is fetching the engine and will send it: wait for it instead of fetching. */
    pending?: true;
    /** The engine's response body, fetched by the client; the worker compiles it as it streams. */
    stream?: ReadableStream<Uint8Array>;
    /** The engine's bytes, where the stream could not be transferred; the worker compiles them. */
    bytes?: ArrayBuffer;
} | {
    protocol: 1;
    kind: 'call';
    id: number;
    method: string;
    args: unknown[];
} | {
    protocol: 1;
    kind: 'dispose';
};
export interface ReplyError {
    name: string;
    message: string;
    code?: string;
    refusal?: unknown;
}
export type HostMessage = 
/** The worker waits for the engine body the client announced as pending; old workers never send it. */
{
    protocol: 1;
    kind: 'wasm-accept';
} | {
    protocol: 1;
    kind: 'wasm-module';
    url: string;
    module: WebAssembly.Module;
    hydration?: string;
    version?: string;
    sequence?: number;
} | {
    protocol: 1;
    kind: 'reply';
    id: number;
    ok: true;
    value: unknown;
} | {
    protocol: 1;
    kind: 'reply';
    id: number;
    ok: false;
    error: ReplyError;
} | {
    protocol: 1;
    kind: 'event';
    name: string;
    payload: unknown;
} | {
    protocol: 1;
    kind: 'progress';
    id: number;
} | {
    protocol: 1;
    kind: 'failure';
    code: SessionFailureCode;
    message: string;
    diagnostics?: string;
};
declare const TRANSFER: unique symbol;
declare const DEFERRED: unique symbol;
export interface DeferredReply<T> {
    readonly [DEFERRED]: true;
    readonly promise: Promise<T | TransferResult<T>>;
}
/** Releases the foreground lane while a reply is pending. */
export declare function deferReply<T>(promise: Promise<T | TransferResult<T>>): DeferredReply<T>;
export declare function isDeferredReply(value: unknown): value is DeferredReply<unknown>;
export interface TransferResult<T> {
    readonly [TRANSFER]: true;
    readonly value: T;
    readonly transfer: Transferable[];
}
/** Transfers ownership of a handler result when replying. */
export declare function transferable<T>(value: T, transfer: Transferable[]): TransferResult<T>;
export declare function isTransferResult(value: unknown): value is TransferResult<unknown>;
/** `Object.hasOwn` for ES2020 targets. */
export declare function hasOwn(value: object, key: PropertyKey): boolean;
export declare function isClientMessage(value: unknown): value is ClientMessage;
export declare function isHostMessage(value: unknown): value is HostMessage;
export {};

// ---- shared/office-session/scheduler.d.ts ----
export type SchedulerLane = 'input' | 'collab' | 'interactive' | 'background';
declare const FOREGROUND_LANES: readonly ["input", "collab", "interactive"];
type ForegroundLane = (typeof FOREGROUND_LANES)[number];
export declare const INPUT_SLICE_MS = 8;
export declare const IDLE_SLICE_MS = 24;
export declare const INPUT_ACTIVE_MS = 1000;
export interface SchedulerMessage {
    lane: ForegroundLane;
    run(): Promise<void> | void;
    userInput?: boolean;
    holdsIdleTasks?: boolean;
    reorderable?: boolean;
    mutates?: boolean;
    reframes?: boolean;
    key?: string;
    replaceableBy?: string;
    supersede?(): void;
}
export type TaskStep = 'done' | 'yield';
export interface SchedulerTask {
    kind: string;
    version: number;
    generation: number;
    run(budgetMs: number): Promise<TaskStep> | TaskStep;
    idleAfterInputMs?: number;
    onStale?(): 'cancel' | 'continue';
    cancel?(): void;
    fail?(error: unknown): void;
}
export interface PureTask<Input = unknown, Result = unknown> {
    kind: string;
    version: number;
    generation: number;
    input: Input;
    transfer?: Transferable[];
    compute(input: Input): Result;
    install(result: Result): Promise<void> | void;
    cancel?(reason?: unknown): void;
}
export interface TaskExecutor {
    run<Input, Result>(job: {
        kind: string;
        input: Input;
        transfer?: Transferable[];
    }): Promise<Result>;
}
export interface SchedulerHost {
    now(): number;
    turn(callback: () => void): void;
    timer(callback: () => void, ms: number): () => void;
    executor?: TaskExecutor;
    failed?(error: unknown): void;
}
export interface ResidentScheduler {
    submit(message: SchedulerMessage): void;
    schedule(task: SchedulerTask): void;
    dispatch<Input, Result>(task: PureTask<Input, Result>): void;
    budget(): number;
    readonly version: number;
    readonly generation: number;
    bump(changes: {
        version?: boolean;
        generation?: boolean;
    }): void;
    pending(): {
        foreground: number;
        background: number;
    };
}
export declare function createResidentScheduler(host: SchedulerHost): ResidentScheduler;
export {};

// ---- shared/office-session/transport.d.ts ----
/** Endpoint seam: ordered reliable delivery; ports and sockets may copy instead of transfer. */
export interface SessionTransport {
    post(message: unknown, transfer?: Transferable[]): void;
    listen(listener: (message: unknown) => void): () => void;
    onError(listener: (error: unknown) => void): () => void;
    close(): void;
}
export interface SessionScope {
    postMessage(message: unknown, transfer: Transferable[]): void;
    addEventListener(type: string, listener: EventListener): void;
    removeEventListener(type: string, listener: EventListener): void;
    close?(): void;
    start?(): void;
}
/** Adapts an existing worker without constructing one. */
export declare function createWorkerTransport(worker: Worker): SessionTransport;
/** Adapts a worker scope or message port. */
export declare function createScopeTransport(scope: SessionScope): SessionTransport;

// ---- shared/office-session/types.d.ts ----
import type { DeferredReply, TransferResult } from './protocol';
import type { ResidentScheduler } from './scheduler';
export declare const SESSION_SUPERSEDED = "SessionSuperseded";
export type SessionScheduler = Pick<ResidentScheduler, 'schedule' | 'dispatch' | 'bump' | 'budget' | 'pending' | 'version' | 'generation'>;
/** Format-owned, structured-cloneable methods. */
export type SessionMethods = Record<string, (...args: any[]) => unknown>;
export type Promisified<M extends SessionMethods> = {
    [K in keyof M]: (...args: Parameters<M[K]>) => Promise<Awaited<ReturnType<M[K]>>>;
};
export type MethodHandlers<M extends SessionMethods, C> = {
    [K in keyof M]: (context: C, ...args: Parameters<M[K]>) => Awaited<ReturnType<M[K]>> | TransferResult<Awaited<ReturnType<M[K]>>> | DeferredReply<Awaited<ReturnType<M[K]>>> | Promise<Awaited<ReturnType<M[K]>> | TransferResult<Awaited<ReturnType<M[K]>>> | DeferredReply<Awaited<ReturnType<M[K]>>>>;
};
export interface MethodPolicy {
    lane: 'input' | 'collab' | 'interactive';
    mutates?: boolean;
    reframes?: boolean;
    reorderable?: boolean;
    key?: string;
    replaceableBy?: string;
    userInput?: boolean;
    holdsIdleTasks?: boolean;
}
export type MethodPolicies<M extends SessionMethods> = {
    [K in keyof M]: MethodPolicy | ((...args: Parameters<M[K]>) => MethodPolicy);
};
export type SessionEvents = Record<string, unknown>;
export interface SessionState {
    format: string;
    stage: 'preview' | 'ready';
    version: number;
    dirty: boolean;
}
export type SessionFailureCode = 'crash' | 'trap' | 'out-of-memory' | 'message' | 'silence' | 'disposed';
/** A terminal session failure. */
export declare class SessionFailure extends Error {
    readonly code: SessionFailureCode;
    readonly diagnostics?: string | undefined;
    constructor(code: SessionFailureCode, message: string, diagnostics?: string | undefined);
}

// ---- shared/pptxDefaultFonts.d.ts ----
import type { FontFaceLoader, FontFaceRequest } from './fontFaceRequest';
export interface RequestedFontFace {
    family: string;
    bold: boolean;
    italic: boolean;
    scripts?: string[];
}
export interface DefaultFontFace {
    family: string;
    bold: boolean;
    italic: boolean;
    bytes: ArrayBuffer;
    kind?: 'primary' | 'coverage';
    /** A lighter family's regular face drawn at its own weight whatever weight the run claims. */
    ownWeight?: boolean;
}
/** A default face the worker registered; its bytes reach the main thread only in the install request. */
export type DefaultFontLanding = Omit<DefaultFontFace, 'bytes'>;
export interface DefaultFontPayload {
    defaultFonts?: DefaultFontLanding[];
}
export declare const defaultFontInstaller = "pptxDefaultFontInstaller";
export type DefaultFontInstallation = {
    [defaultFontInstaller]?: (faces: readonly DefaultFontFace[], allowed?: (family: string) => boolean) => Promise<readonly DefaultFontFace[] | void>;
};
export interface DefaultFontInstallRequest {
    id: number;
    faces: DefaultFontFace[];
}
export declare const fontFaceLoader = "pptxFontFaceLoader";
export type FontFaceLoading = {
    [fontFaceLoader]?: FontFaceLoader;
};
export interface FontFaceLoadRequest extends FontFaceRequest {
    id: number;
}

// ---- structuredExport.d.ts ----
/**
 * Read-only structured export of PPTX content: slides in deck order, each with its shape tree,
 * text stories, tables and placeholders for content the export cannot represent, every record
 * with the location it was read from, and diagnostics for everything omitted. Plain JSON,
 * produced by one Rust walker for sessions and bytes.
 *
 * Reading order is the current shape tree, depth first: slides in deck order, shapes in tree
 * order, a group's descendants at the group's position, table cells row by row. It is the
 * authored order, not a reading order inferred from geometry.
 *
 * `range` anchors are batch text targets in the story offsets of `readContent()`, so a session
 * export's `range` anchor can be a step's `target` at the version it was read at; `notes` and
 * `comment` anchors index the plain text they carry; `sourcePart` anchors address retained source
 * XML by element-child ordinals. Session anchors belong to the version they were read at; ids are
 * deterministic export-tree paths.
 */
import type { OperationRefusal } from '../../../shared/host-contracts/edits';
import type { PptxTextTarget } from './edits';
import type { ExportCompletion, ExportDiagnostic, MarkdownAnchor } from '../../../shared/host-contracts/exports';
export type { ExportCompletion, ExportDiagnostic, ExportSeverity, MarkdownAnchor, } from '../../../shared/host-contracts/exports';
/** `session` anchors resolve against the returned version; `snapshot` ones against the content. */
export type PptxAnchorScope = 'session' | 'snapshot';
/** A half-open range of UTF-16 offsets. */
export interface PptxTextSpan {
    start: number;
    end: number;
}
export type PptxAnchor = {
    kind: 'slide';
    slideId: string;
} | {
    kind: 'shape';
    slideId: string;
    shapeId: string;
} | Extract<PptxTextTarget, {
    kind: 'range';
}> | {
    kind: 'notes';
    slideId: string;
    range: PptxTextSpan;
} | {
    kind: 'comment';
    slideId: string;
    commentId: string;
    range: PptxTextSpan;
} | {
    kind: 'sourcePart';
    part: string;
    partSha256: string;
    path: number[];
};
/**
 * The retained source XML a record was seeded from: `sldId` is the owning slide's `p:sldId/@id`,
 * `sourceId` a shape's `cNvPr/@id`.
 */
export interface PptxSourceProvenance {
    part: string;
    partSha256: string;
    path: number[];
    sldId: number | null;
    sourceId: number | null;
}
export interface PptxStructuredContent extends ExportCompletion {
    schemaVersion: 1;
    anchorScope: PptxAnchorScope;
    readingOrder: 'shapeTree';
    included: {
        hiddenSlides: boolean;
        hiddenShapes: boolean;
        notes: boolean;
        comments: boolean;
        formatting: boolean;
    };
    slides: PptxExportSlide[];
    diagnostics: PptxExportDiagnostic[];
}
export interface PptxExportSlide {
    id: string;
    /** Zero-based position in the current deck, hidden slides counted. */
    index: number;
    anchor: PptxAnchor;
    name: string | null;
    /**
     * `null` when the deck does not record it: such slides are exported with a
     * `visibility-unknown` diagnostic.
     */
    hidden: boolean | null;
    provenance: PptxSourceProvenance | null;
    shapes: PptxExportShape[];
    notes: PptxExportNotes | null;
    comments: PptxExportComment[];
}
/** `unknown` is a shape-tree element only the source holds, anchored by its source location. */
export type PptxExportShapeKind = 'shape' | 'picture' | 'graphicFrame' | 'group' | 'unknown';
export interface PptxExportShape {
    id: string;
    anchor: PptxAnchor;
    kind: PptxExportShapeKind;
    name: string;
    /** Alternative-text title and description. */
    title: string | null;
    description: string | null;
    /** Hidden itself or through a hidden group. */
    hidden: boolean;
    placeholder: {
        type: string | null;
        index: number | null;
    } | null;
    provenance: PptxSourceProvenance | null;
    stories: PptxExportStory[];
    table: PptxExportTable | null;
    object: PptxExportObject | null;
    children: PptxExportShape[];
}
export interface PptxExportStory {
    id: string;
    /** Spans the whole story. */
    anchor: PptxAnchor;
    paragraphs: PptxExportParagraph[];
}
export interface PptxExportParagraph {
    id: string;
    anchor: PptxAnchor;
    paragraphId: string;
    level: number;
    /** The authored alignment, else the inherited one. */
    alignment: string | null;
    /** The paragraph's own bullet, as the session stores it. */
    bulletJson: string | null;
    /** The marker after inheritance and numbering; `null` for a paragraph that is no list item. */
    list: PptxExportList | null;
    runs: PptxExportRun[];
}
/**
 * `character` is the authored `a:buChar` and `font` its typeface, a symbol font when the character
 * names a glyph slot. `marker` is the formatted number, `null` for a scheme that cannot be
 * formatted.
 */
export type PptxExportList = {
    kind: 'bullet';
    character: string;
    font: string | null;
} | {
    kind: 'number';
    scheme: string;
    startAt: number;
    value: number;
    marker: string | null;
};
export type PptxExportMark = {
    kind: 'bold' | 'italic' | 'superscript' | 'subscript' | 'smallCaps' | 'allCaps';
} | {
    kind: 'underline';
    style: string;
};
/** Line breaks are one `\n` unit, fields cover their cached result; unsupported runs are zero-width. */
export type PptxExportRun = {
    anchor: PptxAnchor;
    /** `null` when the export excludes formatting. */
    marks: PptxExportMark[] | null;
    /** A click hyperlink: an external URL, or the part an internal link jumps to. */
    link: {
        href: string;
        external: boolean;
    } | null;
} & ({
    kind: 'text';
    text: string;
} | {
    kind: 'lineBreak';
}
/** A field's cached result; fields are never evaluated. */
 | {
    kind: 'field';
    fieldType: string | null;
    text: string;
} | {
    kind: 'unsupported';
    element: string;
});
/**
 * A table on its grid. Every source cell appears once; `merged` marks a continuation covered by
 * the cell at `mergeOrigin`, whose content PowerPoint does not show.
 */
export interface PptxExportTable {
    columns: number;
    rows: Array<{
        cells: PptxExportTableCell[];
    }>;
}
export interface PptxExportTableCell {
    id: string;
    anchor: PptxAnchor;
    row: number;
    column: number;
    gridSpan: number;
    rowSpan: number;
    merged: boolean;
    mergeOrigin: {
        row: number;
        column: number;
    } | null;
    story: PptxExportStory | null;
}
export type PptxExportObjectKind = 'picture' | 'video' | 'audio' | 'chart' | 'smartArt' | 'embeddedObject' | 'unknown';
/** A placeholder for content the export does not represent; its data is never included. */
export interface PptxExportObject {
    id: string;
    kind: PptxExportObjectKind;
    /** The source element's qualified name, such as `p:graphicFrame`. */
    element: string;
    uri: string | null;
    relationshipIds: string[];
    /** The package parts the object references. */
    parts: string[];
    /** Targets of its external relationships, such as a linked video. */
    externalTargets: string[];
}
/** A slide's speaker notes, as plain text. */
export interface PptxExportNotes {
    id: string;
    anchor: PptxAnchor;
    text: string;
    provenance: PptxSourceProvenance | null;
}
export interface PptxExportComment {
    id: string;
    anchor: PptxAnchor;
    commentId: string;
    author: string | null;
    date: string | null;
    parentId: string | null;
    resolved: boolean;
    text: string;
}
export type PptxExportDiagnosticCode = 'unsupported-content' | 'image-data-omitted' | 'unsupported-numbering' | 'field-cached-result' | 'provenance-unavailable' | 'visibility-unknown' | 'hidden-content-excluded' | 'stories-omitted' | 'formatting-omitted' | 'inherited-content-omitted' | 'notes-structure-omitted' | 'merge-continuation-content-omitted' | 'truncated' | 'markdown-lossy';
export type PptxExportDiagnostic = ExportDiagnostic<PptxExportDiagnosticCode, PptxAnchor>;
/**
 * What to export. Hidden slides and shapes, notes and comments are excluded unless requested, and
 * formatting is included unless turned off. `maxBlocks` defaults to 10,000 (at most 1,000,000;
 * every slide, shape, paragraph, notes story and comment counts) and `maxBytes` to 8,388,608
 * (1,024 to 67,108,864, measured on the compact JSON).
 */
export interface PptxExportOptions {
    includeHiddenSlides?: boolean;
    includeHiddenShapes?: boolean;
    includeNotes?: boolean;
    includeComments?: boolean;
    includeFormatting?: boolean;
    maxBlocks?: number;
    maxBytes?: number;
}
/** `maxBytes` bounds the Markdown text; the default and range are the export's. */
export interface PptxMarkdownOptions {
    maxBytes?: number;
}
/**
 * Markdown rendered from structured content. Each `<!-- pptx-export:N -->` marker precedes the
 * record `anchors` maps it to. Markdown keeps no slide layout, geometry or typography.
 */
export interface PptxMarkdownContent extends ExportCompletion {
    markdown: string;
    anchors: MarkdownAnchor<PptxAnchor>[];
    diagnostics: PptxExportDiagnostic[];
}
/**
 * Options out of range or above a hard maximum, or structured content handed to the renderer that
 * contradicts itself. Unsupported deck content is diagnosed, never refused.
 */
export type PptxExportFailureCode = 'invalid-options' | 'limit-exceeded' | 'invalid-content';
/** Why an export was refused; `target` is the anchor the refusal concerns, if any. */
export interface PptxExportFailure {
    code: PptxExportFailureCode;
    target: PptxAnchor | null;
    message: string;
}
export type PptxExportRefusal = OperationRefusal<PptxExportFailure>;
/** A session export: the content with the version it was read at, or a refusal. */
export type PptxExportResult<T> = {
    ok: true;
    version: string;
    content: T;
} | PptxExportRefusal;
/** A headless export or rendering the engine refused as data. */
export declare class PptxExportError extends Error {
    readonly failure: PptxExportFailure;
    constructor(failure: PptxExportFailure);
}

// ---- textFormatting.d.ts ----
import type { StorySnapshot, TextStyle } from './types';
export interface EffectiveTextStyle {
    bold: boolean;
    italic: boolean;
    underline: string;
    strike?: string;
    fontSizePt: number;
    color: string;
    fontFamily: string;
}
export declare const DEFAULT_EDITOR_TEXT_STYLE: EffectiveTextStyle;
export interface SelectionTextFormatting {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strikethrough?: boolean;
    fontSize?: number;
    textColor?: string;
    fontFamily?: string;
}
export declare function selectionFormattingFromStory(story: StorySnapshot, anchor: number, focus: number, fallback: EffectiveTextStyle): SelectionTextFormatting;
export declare function storyFormattingFromStory(story: StorySnapshot, fallback: EffectiveTextStyle): SelectionTextFormatting;
export declare function effectiveStyleFromSelection(story: StorySnapshot, anchor: number, focus: number, fallback: EffectiveTextStyle): EffectiveTextStyle;
export declare function typingStyle<T extends {
    strike?: string | null;
}>(style: T): T;
export declare function insertionStyle<T extends {
    strike?: string | null;
}>(style: T): T;
export declare function insertionStyleFromSelection(story: StorySnapshot, anchor: number, focus: number, storedMarks: TextStyle): TextStyle;
export declare function insertionEchoRun(story: StorySnapshot, anchor: number, focus: number, storedMarks: TextStyle): {
    neighbour: 'before' | 'after';
    start: number;
    end: number;
    paragraphId: string;
} | null;

// ---- types.d.ts ----
export interface TextStyle {
    bold?: boolean;
    italic?: boolean;
    fontSizePt?: number;
    color?: string;
    fontFamily?: string;
    underline?: string;
    strike?: string;
    spacingPt?: number;
    baselinePct?: number;
    /** `#rrggbb` drawn behind the text (`a:highlight`); `null` in a patch removes it. */
    highlight?: string | null;
}
export type TextStylePatch = TextStyle;
export interface TextStyleSnapshot {
    bold: boolean | null;
    italic: boolean | null;
    fontSizePt: number | null;
    color: string | null;
    fontFamily: string | null;
    underline: string | null;
    strike?: string | null;
    spacingPt?: number | null;
    baselinePct?: number | null;
    /** `a:rPr@kern`: the smallest size, in points, the run is kerned at. */
    kernPt?: number | null;
    /** `a:rPr@cap`: how the run is cased when drawn, never in the stored text. */
    caps?: 'none' | 'small' | 'all' | null;
    /** `#rrggbb`; absent without a highlight, `null` when the selection mixes them. */
    highlight?: string | null;
}
/** Where a link goes: an address, or a slide of the deck by id. */
export type HyperlinkTarget = {
    kind: 'url';
    href: string;
} | {
    kind: 'slide';
    slideId: string;
};
/** A link an edit set on a run; `none` removes the link the file gave it. */
export type TextRunLink = HyperlinkTarget | {
    kind: 'none';
};
export interface TextRunSnapshot {
    text: string;
    style: TextStyleSnapshot;
    /** The run's edited link; absent keeps what the file declares. */
    link?: TextRunLink;
}
/** `a:lnSpc`, `a:spcBef` or `a:spcAft`: a percentage (1.5 is 150%) or points. */
export type ParagraphSpacing = {
    type: 'percent';
    value: number;
} | {
    type: 'points';
    value: number;
};
/** The typeface a list marker is drawn in. */
export type BulletFont = {
    type: 'followText';
} | {
    type: 'typeface';
    value: string;
};
/**
 * Paragraph properties a range sets on every paragraph it touches; absent fields stay as they
 * are. `bullet` and `numbering` both set the list marker, so give at most one; `null` removes it.
 */
export interface ParagraphPropertiesPatch {
    /** A one-character marker and its typeface; without one the marker follows the text's font. */
    bullet?: {
        char: string;
        font?: string;
    } | null;
    /** An `a:buAutoNum` scheme, such as `arabicPeriod`, and the first number, 1 by default. */
    numbering?: {
        scheme: string;
        startAt?: number;
    } | null;
    /** 0 to 8. */
    level?: number;
    /** Moves each paragraph this many levels, staying within 0 to 8. */
    levelDelta?: number;
    /** A multiple of single spacing, or exact points. */
    lineSpacing?: {
        multiple: number;
    } | {
        points: number;
    };
    spaceBeforePt?: number;
    spaceAfterPt?: number;
}
/** OOXML `a:pPr@algn` token. */
export type ParagraphAlignment = 'l' | 'ctr' | 'r' | 'just';
export interface ParagraphSnapshot {
    id: string;
    alignment: string | null;
    level: number;
    bulletJson: string | null;
    /** Set by edits over what the file declares; effective values in a formatting read. */
    bulletFont?: BulletFont;
    /** `a:pPr@marL` in EMU. */
    marginLeft?: number;
    /** `a:pPr@indent` in EMU. */
    indent?: number;
    lineSpacing?: ParagraphSpacing;
    spaceBefore?: ParagraphSpacing;
    spaceAfter?: ParagraphSpacing;
    runs: TextRunSnapshot[];
}
export interface StorySnapshot {
    id: string;
    length: number;
    paragraphs: ParagraphSnapshot[];
}
export interface PptxTextSearchOptions {
    /** Defaults to false. */
    caseSensitive?: boolean;
    /** Maximum matches; unlimited by default. */
    limit?: number;
}
/**
 * A caret position in a story that later edits, undo, redo and remote updates
 * move along with the text. Plain data; `position` is opaque.
 */
export interface PptxCaretAnchor {
    storyId: string;
    position: string;
}
/** Zero-based slide index; story-local UTF-16 offsets. */
export interface PptxTextMatch {
    slideIndex: number;
    slideId: string;
    shapeId: string;
    storyId: string;
    start: number;
    end: number;
    text: string;
}
export type ShapeKind = 'shape' | 'picture' | 'graphicFrame' | 'group';
/** Hue and hue offsets use turns; other values use fractions. */
export type ColorTransform = {
    kind: 'tint' | 'shade' | 'hue' | 'hueMod' | 'hueOff' | 'sat' | 'satMod' | 'satOff' | 'lum' | 'lumMod' | 'lumOff' | 'red' | 'redMod' | 'redOff' | 'green' | 'greenMod' | 'greenOff' | 'blue' | 'blueMod' | 'blueOff' | 'alpha' | 'alphaMod' | 'alphaOff';
    value: number;
} | {
    kind: 'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma';
};
export interface ColorValue {
    rgb?: string;
    themeColor?: string;
    themeTint?: string;
    themeShade?: string;
    auto?: boolean;
    luminanceModulation?: number;
    luminanceOffset?: number;
    saturationModulation?: number;
    alpha?: number;
    /** Overrides legacy colour modifiers; legacy alpha applies without an alpha step. */
    transforms?: ColorTransform[];
}
export interface ShapeGradient {
    type: string;
    angle?: number;
    stops: Array<{
        position: number;
        color: ColorValue;
    }>;
}
/** An authored fill as the deck stores it. */
export interface ShapeFill {
    type: string;
    color?: ColorValue;
    gradient?: ShapeGradient;
}
export interface ShapeLineEnd {
    type: string;
    width: string | null;
    length: string | null;
}
/** An authored outline as the deck stores it; `width` is EMU. */
export interface ShapeOutline {
    width?: number;
    color?: ColorValue;
    gradient?: ShapeGradient;
    style?: string;
    cap?: string;
    join?: string;
    headEnd?: ShapeLineEnd;
    tailEnd?: ShapeLineEnd;
}
export type BlipEffect = {
    type: 'biLevel';
    threshold: number;
} | {
    type: 'grayscale';
} | {
    type: 'luminance';
    brightness: number;
    contrast: number;
} | {
    type: 'duotone';
    shadow: ColorValue | null;
    highlight: ColorValue | null;
} | {
    type: 'colorChange';
    from: ColorValue | null;
    to: ColorValue | null;
    useAlpha?: boolean;
};
export interface ShapeSnapshot {
    id: string;
    sourceId: number;
    kind: ShapeKind;
    name: string;
    /** `p:cNvPr/@title`, the alternative-text title. */
    title?: string;
    /** `p:cNvPr/@descr`, the alternative-text description. */
    description?: string;
    /** True when `p:cNvPr` carries the a16 decorative extension; omitted when false. */
    decorative?: boolean;
    /** True once an edit set the alternative text, which save then writes; omitted when false. */
    altTextEdited?: boolean;
    x: number;
    y: number;
    width: number;
    height: number;
    rotationDeg: number;
    flipH: boolean;
    flipV: boolean;
    /** The geometry the shape draws at, present only while it has none of its own. */
    inherited?: InheritedGeometry | null;
    /** Hides this shape and its descendants; omitted when false. */
    hidden?: boolean;
    textBox?: boolean;
    autofit?: TextAutofitMode;
    textInsets?: TextInsets;
    aspectRatioLocked?: boolean;
    geometry: string;
    adjustValues: Record<string, number>;
    placeholder: unknown | null;
    fill: ShapeFill | null;
    resolvedFillColor: string | null;
    outline: ShapeOutline | null;
    resolvedOutlineColor: string | null;
    mediaPartPath: string | null;
    /** Image data added to this session, retained across saves. */
    pendingMedia?: {
        contentType: string;
        base64: string;
    } | null;
    blipEffects?: BlipEffect[];
    /** A picture's `a:srcRect` an edit set, in thousandths of a percent per edge; absent keeps the file's. */
    crop?: {
        left: number;
        top: number;
        right: number;
        bottom: number;
    };
    graphic: unknown | null;
    textStories: StorySnapshot[];
    children: ShapeSnapshot[];
    /** A group's child coordinate space (`a:chOff`, `a:chExt`). */
    childRect?: ShapeRect;
    /** The source path of the shape a duplicate was copied from. */
    copyOf?: string;
    /** The video or audio a picture plays. @experimental */
    media?: MediaSnapshot;
}
/** The transform a placeholder takes from its layout or master. */
export interface InheritedGeometry {
    x: number;
    y: number;
    width: number;
    height: number;
    rotationDeg: number;
    flipH: boolean;
    flipV: boolean;
}
/** Stored layout or master settings; omitted boolean attributes default to true and do not gate slide placeholders. */
export interface HeaderFooterSettings {
    slideNumber: boolean;
    footer: boolean;
    date: boolean;
    header: boolean;
}
/** Session shape id and text of the first visible slide placeholder in shape order, including groups; text joins stories with newlines and preserves empty text.
 * Slide number fields use firstSlideNum (default 1) plus deck index, counting hidden slides; fixed text stays unchanged. */
export interface SlideHeaderFooterText {
    shapeId: string;
    text: string;
}
/** Stored date text; field is the first datetime* field type (updates on display), or null for fixed text. */
export interface SlideDateText extends SlideHeaderFooterText {
    field: string | null;
}
/** Visible placeholders from the slide itself, independent of stored settings; missing placeholders are null. */
export interface SlideHeaderFooter {
    footer: SlideHeaderFooterText | null;
    slideNumber: SlideHeaderFooterText | null;
    date: SlideDateText | null;
}
export interface SlideLayoutSnapshot {
    /** Layout settings, falling back to the master; null when neither stores p:hf. */
    headerFooter?: HeaderFooterSettings | null;
    name: string | null;
    type: string | null;
}
export interface SlideSnapshot {
    headerFooter?: SlideHeaderFooter | null;
    title?: string | null;
    hidden?: boolean | null;
    layout?: SlideLayoutSnapshot | null;
    id: string;
    sourcePartPath: string | null;
    layoutPartPath: string | null;
    name: string | null;
    /** Speaker notes as plain text; absent when the slide has none. */
    notes?: string;
    /** The slide's own background; absent when it inherits the layout's. */
    background?: ShapeFill;
    /** `true` once an edit changed the background from the one the file declares. */
    backgroundEdited?: boolean;
    /** An image an edit stretched over the slide as its background. */
    backgroundPicture?: {
        mediaPartPath?: string;
    };
    shapes: ShapeSnapshot[];
    /** How the slideshow brings the slide in and moves past it; absent without a transition. */
    transition?: SlideTransition;
    /** The effects of the slide's main sequence, in the order they play; absent without any. */
    animations?: AnimationSnapshot[];
}
/** Transition kinds the slideshow plays; any other kind plays as a cut. */
export type SlideTransitionKind = 'none' | 'cut' | 'fade' | 'push' | 'wipe' | 'split' | 'reveal' | 'cover' | 'uncover' | 'zoom';
/**
 * The way a transition moves: `left`, `right`, `up`, `down` and the diagonals for push, wipe,
 * cover and uncover; `left` and `right` for reveal; `in` and `out` for zoom; and for split the
 * axis and the way it opens.
 */
export type SlideTransitionDirection = 'left' | 'right' | 'up' | 'down' | 'leftUp' | 'rightUp' | 'leftDown' | 'rightDown' | 'in' | 'out' | 'horizontalIn' | 'horizontalOut' | 'verticalIn' | 'verticalOut';
/** `p:transition`: how a slide enters in the slideshow, and when the slideshow moves on. */
export interface SlideTransition {
    /** A {@link SlideTransitionKind}, or the name of an effect the slideshow plays as a cut. */
    kind: SlideTransitionKind | (string & {});
    direction?: SlideTransitionDirection;
    /** A fade, cut or reveal passes through black. */
    throughBlack?: boolean;
    durationMs: number;
    advanceOnClick: boolean;
    /** Moves to the next slide this long after the slide starts, its effects done. */
    advanceAfterMs?: number;
}
/** A change to a slide's transition: each field given replaces that field. */
export interface SlideTransitionPatch {
    kind?: SlideTransitionKind;
    direction?: SlideTransitionDirection;
    throughBlack?: boolean;
    durationMs?: number;
    advanceOnClick?: boolean;
    /** `null` stops advancing after a time. */
    advanceAfterMs?: number | null;
}
export type AnimationClass = 'entrance' | 'exit' | 'emphasis' | 'path' | 'verb' | 'media';
/** When an effect starts: on a click, with the effect before it, or once it ends. */
export type AnimationTrigger = 'onClick' | 'withPrevious' | 'afterPrevious';
/** Entrance and exit effects the slideshow plays; an exit's `growTurn` shrinks and turns. */
export type AnimationEntranceEffect = 'appear' | 'fade' | 'fly' | 'float' | 'wipe' | 'zoom' | 'growTurn';
export type AnimationEmphasisEffect = 'pulse' | 'spin' | 'growShrink' | 'transparency';
export type AnimationEffectName = AnimationEntranceEffect | AnimationEmphasisEffect;
/**
 * An effect's direction: where `fly` and `wipe` come from or go to (`bottom`, `left`, `right`,
 * `top`), the way `float` moves (`up`, `down`), the centre `zoom` uses (`object`, `slide`), the
 * way `spin` turns (`clockwise`, `counterClockwise`) and the sides `growShrink` scales (`both`,
 * `horizontal`, `vertical`).
 */
export type AnimationDirection = 'bottom' | 'left' | 'right' | 'top' | 'up' | 'down' | 'object' | 'slide' | 'clockwise' | 'counterClockwise' | 'both' | 'horizontal' | 'vertical';
/** One effect of a slide's main sequence. */
export interface AnimationSnapshot {
    id: string;
    /** The shape it plays on; `null` for an effect on something the deck does not model. */
    shapeId: string | null;
    class: AnimationClass;
    /** A modeled effect; absent for one the slideshow plays as appear or disappear. */
    effect?: AnimationEffectName;
    direction?: AnimationDirection;
    /** Degrees of a spin, the percent a grow or shrink scales to, or how transparent in percent. */
    amount?: number;
    trigger: AnimationTrigger;
    delayMs: number;
    durationMs: number;
    /** The text builds one first-level paragraph after another, each its own step. */
    byParagraph?: boolean;
    /** The first and last paragraph an effect on part of the text plays on. */
    paragraphs?: [number, number];
}
/** A new effect on a shape at the top of its slide. */
export interface AnimationDraft {
    shapeId: string;
    class: 'entrance' | 'exit' | 'emphasis';
    effect: AnimationEffectName;
    direction?: AnimationDirection;
    amount?: number;
    trigger?: AnimationTrigger;
    delayMs?: number;
    durationMs?: number;
    byParagraph?: boolean;
    /** Its place in the slide's sequence; last when omitted. */
    index?: number;
}
/** A change to an effect: each field given replaces that setting. */
export interface AnimationPatch {
    class?: 'entrance' | 'exit' | 'emphasis';
    effect?: AnimationEffectName;
    direction?: AnimationDirection;
    amount?: number;
    trigger?: AnimationTrigger;
    delayMs?: number;
    durationMs?: number;
    byParagraph?: boolean;
}
export interface AnimationReceipt {
    slideId: string;
    animationId: string;
    index: number;
}
/** What a slideshow needs to play a slide. */
export interface SlideMotion {
    transition?: SlideTransition;
    animations?: AnimationSnapshot[];
    /** The shapes under each animated group, by the group's id. */
    members?: Record<string, string[]>;
}
export interface DeckSnapshot {
    widthEmu: number;
    heightEmu: number;
    slides: SlideSnapshot[];
    commentFlavor?: CommentFlavor;
    comments?: CommentSnapshot[];
    /** Named runs of slides in deck order; every slide is in one when any exists. */
    sections?: SectionSnapshot[];
}
/** A named run of slides. */
export interface SectionSnapshot {
    id: string;
    name: string;
    slideIds: string[];
}
export interface SectionReceipt {
    sectionId: string;
    /** The section's place among the sections after the edit; `null` once removed. */
    index: number | null;
}
/** A slide size in EMU and its `p:sldSz/@type`, absent for a custom size. */
export interface SlideSize {
    widthEmu: number;
    heightEmu: number;
    sizeType?: string;
}
/** `scale` shrinks or grows everything by one factor to fit, centred; `keep` leaves shapes in place. */
export type SlideSizeMode = 'scale' | 'keep';
export interface SlideSizeReceipt {
    before: SlideSize;
    after: SlideSize;
    /** The factor shapes were scaled by, 1 when they kept their size. */
    scale: number;
}
/** A slide background: a fill, an image stretched over the slide, or the layout's or master's. */
export type SlideBackground = {
    kind: 'fill';
    fill: ShapeFill;
} | {
    kind: 'picture';
    picture: PictureMedia;
} | {
    kind: 'inherit';
};
export interface SlideBackgroundReceipt {
    slideId: string;
    before: ShapeFill | null;
    after: ShapeFill | null;
    /** The slide shows an image an edit set. */
    picture?: boolean;
}
/** A slide's own background as a toolbar shows it. */
export type SlideBackgroundSummary = {
    kind: 'color';
    color?: string;
} | {
    kind: 'gradient';
} | {
    kind: 'picture';
} | {
    kind: 'none';
};
/** A master or layout as the master view lists them: each master, then its layouts. */
export interface MasterSummary {
    id: string;
    index: number;
    kind: 'master' | 'layout';
    partPath: string;
    name: string | null;
    layoutType: string | null;
    /** A layout's master. */
    masterId?: string;
}
/** Legacy comments or modern threads. */
export type CommentFlavor = 'legacy' | 'modern';
export interface CommentSnapshot {
    id: string;
    slideId: string;
    author: string;
    initials: string;
    text: string;
    created: string | null;
    xEmu: number;
    yEmu: number;
    /** Set on a reply; names the thread root. */
    parentId: string | null;
    resolved: boolean;
    /** The shape a root comment sits on while the shape exists; its pin follows the shape. */
    shapeId?: string;
}
/** Who edits a comment, as comments name their author: initials left out stand for none. */
export interface CommentEditor {
    name: string;
    initials?: string;
}
/** A new root comment: a point of its slide in EMU, or one of its shapes. */
export interface CommentDraft {
    author: string;
    initials?: string;
    text: string;
    /** An ISO 8601 time. */
    created: string;
    /** Without a point, a comment on a shape sits at the top right of the shape's top-level box. */
    xEmu?: number;
    yEmu?: number;
    shapeId?: string;
}
/**
 * What a find or replace looks for. Matches stay inside one paragraph and never overlap.
 * @experimental
 */
export interface PptxTextQuery {
    text: string;
    /**
     * Compares letters with their case. False when omitted, so `a` finds `A`; `findText` and a
     * `search` target instead match case unless `matchCase` is false.
     */
    matchCase?: boolean;
    /** Only occurrences no letter, digit or underscore touches. */
    wholeWord?: boolean;
    /** Looks in speaker notes too; true when omitted. */
    includeNotes?: boolean;
}
/**
 * One occurrence of a query, in slide order and then in the order a slide's text reads.
 * @experimental
 */
export interface PptxTextQueryMatch {
    slideIndex: number;
    slideId: string;
    /** The shape and story holding it; both absent in the slide's notes. */
    shapeId?: string;
    storyId?: string;
    /** UTF-16 offsets in the story, as a `range` target takes them, or in the notes. */
    start: number;
    end: number;
    text: string;
    /** The paragraph's text just before and after it. */
    before: string;
    after: string;
    /** False inside a field, such as a date, which a replacement leaves alone. */
    replaceable: boolean;
}
/** @experimental */
export interface PptxTextQueryResult {
    matches: PptxTextQueryMatch[];
    /** More matches exist than were returned. */
    truncated: boolean;
}
/** @experimental */
export interface PptxReplaceAllReceipt {
    replaced: number;
    /** Matches left alone because they are in a field. */
    skipped: number;
    changedSlides: string[];
    changedStories: string[];
}
export interface CommentReceipt {
    commentId: string;
    slideId: string;
    parentId: string | null;
    resolved: boolean;
}
export interface SlideReceipt {
    slideId: string;
    fromIndex: number | null;
    toIndex: number | null;
}
export interface ShapeReceipt {
    slideId: string;
    shapeId: string;
    index: number;
}
export interface ShapeZOrderReceipt {
    slideId: string;
    shapeId: string;
    fromIndex: number;
    toIndex: number;
}
export interface ShapeRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
export interface TransformReceipt {
    slideId: string;
    shapeId: string;
    before: ShapeRect;
    after: ShapeRect;
}
export interface TextReceipt {
    storyId: string;
    start: number;
    end: number;
    text: string;
}
export type TextAutofitMode = 'normal' | 'none';
/** Text body margins (`a:bodyPr/@lIns`, `tIns`, `rIns`, `bIns`), in EMU. */
export interface TextInsets {
    left?: number;
    top?: number;
    right?: number;
    bottom?: number;
}
export interface ShapeDraft {
    name: string;
    rect: ShapeRect;
    text: string;
    style: TextStyle;
    autofit?: TextAutofitMode;
    textInsets?: TextInsets;
}
export interface PresetShapeDraft {
    name: string;
    geometry: string;
    rect: ShapeRect;
    fill?: string | null;
    /** Text the shape holds, centred. */
    text?: ShapeText;
}
/** Text for a new shape: its paragraphs separated by `\n`, every run in `style`. */
export interface ShapeText {
    text: string;
    style?: TextStyle;
}
/** Puts a slide's placeholder shape on the layout's placeholder shape `layoutShapeId`. */
export interface PlaceholderMapping {
    shapeId: string;
    layoutShapeId: number;
}
export interface PictureDraft {
    name: string;
    rect: ShapeRect;
    /** The image's MIME type, e.g. `image/png`. */
    contentType: string;
    /** The image bytes, base64-encoded. */
    mediaBase64: string;
}
/** `a:prstDash` values a stroke takes; `solid` removes the dash. */
export type LineDash = 'solid' | 'dot' | 'dash' | 'lgDash' | 'dashDot' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDot' | 'sysDashDot' | 'sysDashDotDot';
/** `a:headEnd` and `a:tailEnd` types; `none` removes the end. */
export type LineEndType = 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
/** A stroke to set; `{}` removes the outline. */
export interface ShapeStroke {
    color?: string;
    widthPt?: number;
    dash?: LineDash;
    headEnd?: LineEndType;
    tailEnd?: LineEndType;
}
/** New geometry for one shape, in EMU and degrees; absent fields stay as they are. */
export interface ShapeTransformEntry {
    shapeId: string;
    rect?: ShapeRect;
    rotationDeg?: number;
    flipH?: boolean;
    flipV?: boolean;
    aspectRatioLocked?: boolean;
}
export interface ShapeGeometry {
    rect: ShapeRect;
    rotationDeg: number;
    flipH: boolean;
    flipV: boolean;
    aspectRatioLocked: boolean;
}
export interface ShapeTransformReceipt {
    slideId: string;
    changes: {
        shapeId: string;
        before: ShapeGeometry;
        after: ShapeGeometry;
    }[];
}
/** How shapes line up: an edge or center to align, or even gaps to distribute. */
export type ArrangeMode = 'alignLeft' | 'alignCenter' | 'alignRight' | 'alignTop' | 'alignMiddle' | 'alignBottom' | 'distributeHorizontally' | 'distributeVertically';
/** Where shapes move in their slide's paint order: to the top or bottom together, or each one step. */
export type ZOrder = 'front' | 'forward' | 'backward' | 'back';
/** What shapes align against: the slide, or the box around the shapes. */
export type ArrangeRelative = 'slide' | 'selection';
/** The shapes a structural edit made or kept, in paint order. */
export interface ShapesReceipt {
    slideId: string;
    shapeIds: string[];
}
/** A straight line from `start` to `end`, in EMU, saved as a connector. */
export interface LineDraft {
    name: string;
    start: {
        x: number;
        y: number;
    };
    end: {
        x: number;
        y: number;
    };
    stroke?: ShapeStroke;
}
export interface ShapeFillReceipt {
    slideId: string;
    shapeId: string;
    before: string | null;
    after: string | null;
}
export interface ShapeStrokeReceipt {
    slideId: string;
    shapeId: string;
    before: ShapeStroke | null;
    after: ShapeStroke | null;
}
export interface ShapeAdjustReceipt {
    slideId: string;
    shapeId: string;
    before: Record<string, number>;
    after: Record<string, number>;
}
export interface HistoryResult {
    applied: boolean;
    snapshot: DeckSnapshot;
}
/** Renderer stage latencies of one profiled slide layout, in ms. */
export interface LayoutProfile {
    scopeMs: number;
    layoutMs: number;
    serializeMs: number;
}
export interface ProfiledLayout {
    layout: SlideDisplayList;
    profile: LayoutProfile;
}
/** Boundary stage latencies of one profiled edit, in ms. */
export interface EditProfile {
    parseMs: number;
    applyMs: number;
    serializeMs: number;
}
export interface HistoryProfile {
    undoMs: number;
    snapshotMs: number;
    serializeMs: number;
}
export interface Profiled<T, P = EditProfile> {
    receipt: T;
    profile: P;
}
export interface PptxFontFace {
    family: string;
    bold?: boolean;
    italic?: boolean;
    bytes: Uint8Array;
}
export type GeometryPathCommand = {
    type: 'move';
    x: number;
    y: number;
} | {
    type: 'line';
    x: number;
    y: number;
} | {
    type: 'quad';
    cpx: number;
    cpy: number;
    x: number;
    y: number;
} | {
    type: 'cubic';
    cp1x: number;
    cp1y: number;
    cp2x: number;
    cp2y: number;
    x: number;
    y: number;
} | {
    type: 'close';
};
export type Paint = {
    kind: 'solid';
    color: string;
} | {
    kind: 'gradient';
    gradientType: 'linear' | 'radial' | 'rectangular' | 'path';
    angleDeg?: number;
    stops: Array<{
        position: number;
        color: string;
    }>;
};
export interface StrokeEnd {
    kind: string;
    width: number;
    length: number;
}
export interface Stroke {
    /** Solid colour or first gradient stop. */
    color: string;
    width: number;
    dashed?: boolean;
    paint?: Paint;
    join?: 'round' | 'bevel' | 'miter';
    headEnd?: StrokeEnd;
    tailEnd?: StrokeEnd;
}
/** An `a:outerShdw`: a blurred copy of the shape's own path, offset and tinted. */
export interface Shadow {
    paths?: Array<{
        path: GeometryPathCommand[];
        fill: boolean;
        stroke?: Stroke;
    }>;
    color: string;
    blur?: number;
    dx?: number;
    dy?: number;
    scaleX?: number;
    scaleY?: number;
}
export interface PrimitiveTransform {
    rotationDeg?: number;
    flipH?: boolean;
    flipV?: boolean;
}
interface PrimitiveBase {
    objectId: number;
    shapeId?: string;
    x: number;
    y: number;
    w: number;
    h: number;
    transform?: PrimitiveTransform;
}
export interface ShapePrimitive extends PrimitiveBase {
    kind: 'shape';
    name: string;
    geometry: string;
    path: GeometryPathCommand[];
    /** A rectangle substitutes for the authored outline or clip. */
    geometryFallback?: boolean;
    clip?: GeometryPathCommand[];
    evenOdd?: boolean;
    adjustValues?: Record<string, number>;
    fill?: Paint;
    stroke?: Stroke;
    shadow?: Shadow;
}
/** An `a:blip` colour transform, colours already resolved to `#rrggbbaa`. */
export type ImageEffect = {
    kind: 'biLevel';
    threshold: number;
} | {
    kind: 'grayscale';
} | {
    kind: 'alpha';
    amount: number;
} | {
    kind: 'luminance';
    brightness: number;
    contrast: number;
} | {
    kind: 'duotone';
    shadow: string;
    highlight: string;
} | {
    kind: 'colorChange';
    from: string;
    to: string;
    useAlpha?: boolean;
};
export interface ImageCrop {
    left?: number;
    top?: number;
    right?: number;
    bottom?: number;
}
export interface ImagePrimitive extends PrimitiveBase {
    kind: 'image';
    name: string;
    assetId?: string;
    /** Applied to the bitmap in order before it is drawn. */
    effects?: ImageEffect[];
    /** Fraction of the source discarded per edge, from `a:srcRect`. */
    crop?: ImageCrop;
    /** Bitmap destination within the picture frame. */
    destination?: {
        x: number;
        y: number;
        w: number;
        h: number;
    };
    /** `a:tile`: repeat the picture at its own size, scaled by these fractions. */
    tile?: {
        scaleX: number;
        scaleY: number;
    };
    /** Outline the picture is masked to, when its `spPr` gives it one. */
    path?: GeometryPathCommand[];
    /** A rectangle substitutes for the authored mask. */
    geometryFallback?: boolean;
    stroke?: Stroke;
    shadow?: Shadow;
}
export interface CaretStop {
    position: number;
    x: number;
}
export interface PositionedGlyph {
    glyphId: number;
    cluster: number;
    x: number;
    advance: number;
    xOffset: number;
    yOffset: number;
}
export interface PositionedTextRun {
    text: string;
    start: number;
    end: number;
    x: number;
    width: number;
    fontId: number;
    fontFamily: string;
    fontSizePx: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike?: string;
    color: string;
    /** Filled behind the run from its ascent to its descent. */
    highlight?: string;
    letterSpacingPx?: number;
    baselineOffsetPx?: number;
    /** `false` when layout shaped the run without kerning, below its `kern` threshold; absent when kerned. */
    kerning?: false;
    glyphs: PositionedGlyph[];
}
export interface PositionedTextLine {
    columnOffset?: number;
    x: number;
    y: number;
    width: number;
    height: number;
    baseline: number;
    start: number;
    end: number;
    runs: PositionedTextRun[];
    caretStops: CaretStop[];
}
export interface TextBoxPrimitive extends PrimitiveBase {
    kind: 'textBox';
    storyId?: string;
    placeholderType?: string;
    anchor: 'top' | 'center' | 'bottom';
    paragraphs: Array<{
        align?: 'left' | 'center' | 'right' | 'justify';
        level: number;
        languages?: TextLanguage[];
        links?: TextLink[];
        runs: Array<{
            text: string;
            fontFamily: string;
            fontSizePt: number;
            bold?: boolean;
            italic?: boolean;
            underline?: boolean;
            color: string;
        }>;
    }>;
    lines: PositionedTextLine[];
    overflow?: boolean;
    /** `a:rPr/a:effectLst`: the shadow the box's glyphs are drawn with. */
    textShadow?: Shadow;
}
/** UTF-16 offsets into the paragraph's concatenated run text. */
export interface TextLanguage {
    start: number;
    end: number;
    lang: string;
}
/** UTF-16 offsets into the paragraph's concatenated run text. */
export interface TextLink {
    start: number;
    end: number;
    target: TextLinkTarget;
}
export type TextLinkTarget = {
    kind: 'url';
    href: string;
} | {
    kind: 'slide';
    index: number;
} | {
    kind: 'jump';
    jump: 'next' | 'previous' | 'first' | 'last';
} | {
    kind: 'slideId';
    slideId: string;
};
export interface PlaceholderPrimitive extends PrimitiveBase {
    kind: 'placeholder';
    name: string;
    label?: string;
}
/** A plotted chart. Its parts paint clipped to the chart rectangle, and
 *  `label` is the screen-reader summary of the whole chart. */
export interface ChartPrimitive extends PrimitiveBase {
    kind: 'chart';
    name: string;
    label: string;
    primitives: SlidePrimitive[];
    /** The plotted values as text, for assistive technology, with no categories
     *  or series when the chart caches no points. Older engines and charts over
     *  the size cap leave it out. */
    data?: ChartData;
}
/** What a chart plots: one row per category and one column per series. */
export interface ChartData {
    categories: string[];
    series: ChartDataSeries[];
}
export interface ChartDataSeries {
    name?: string;
    /** Each category's value as the chart's data labels would show it; `null`
     *  where the chart has no number. */
    values: (string | null)[];
}
/** A laid-out table. Its cells paint clipped to the table rectangle, and
 *  `label` is the screen-reader summary of the whole table. */
export interface TablePrimitive extends PrimitiveBase {
    kind: 'table';
    name: string;
    label: string;
    primitives: SlidePrimitive[];
    /** The row and column structure, for assistive technology. Older engines
     *  leave it out. */
    grid?: TableGrid;
}
export interface TableGrid {
    rows: number;
    columns: number;
    /** Cells that start a span, in row then column order; cells merged into
     *  another one are left out. */
    cells: TableGridCell[];
}
export interface TableGridCell {
    row: number;
    column: number;
    rowSpan: number;
    columnSpan: number;
    /** `column` heads its column (the header row), `row` heads its row (the
     *  first column). */
    header?: 'column' | 'row';
    /** The `[start, end)` range of the table's `primitives` that hold the
     *  cell's text. */
    primitives: [number, number];
}
export type SlidePrimitive = ShapePrimitive | ImagePrimitive | TextBoxPrimitive | PlaceholderPrimitive | ChartPrimitive | TablePrimitive;
/** What `p:cNvPr` says about a shape for assistive technology. */
export interface ShapeAltText {
    title?: string;
    description?: string;
    /** The shape, or a group around it, is marked decorative. */
    decorative?: boolean;
    /** The nearest enclosing group with alternative text, by its key in `altText`. */
    group?: string;
    /** Where the shape starts in `primitives` when what paints it carries no shape id. */
    primitive?: number;
}
export interface SlideDisplayList {
    contractVersion: number;
    width: number;
    height: number;
    background?: Paint;
    primitives: SlidePrimitive[];
    /** Alternative text by shape id, for the shapes that have some. */
    altText?: Record<string, ShapeAltText>;
    /** The shape holding the slide's title placeholder. */
    titleShape?: string;
    /** The video and audio the slide's pictures play, by shape id. @experimental */
    media?: Record<string, MediaSnapshot>;
}
export type HitTestResult = {
    kind: 'shape';
    shapeId: string;
} | {
    kind: 'text';
    shapeId: string;
    storyId: string;
    position: number;
};
export interface UpdateEvent {
    origin: 'local' | 'remote';
    update: Uint8Array;
}
export interface TextParagraphDraft {
    bullet?: boolean;
    alignment?: ParagraphAlignment | 'justLow' | 'dist' | 'thaiDist' | null;
    runs: Array<{
        text: string;
        style?: TextStyle;
    }>;
}
export interface TableReceipt {
    slideId: string;
    shapeId: string;
    rowCount: number;
    columnCount: number;
    newCellRefs: string[];
}
/** Fractions of a picture's image cut away at each edge, each from 0, leaving at least 1%. */
export interface PictureCropFractions {
    left: number;
    top: number;
    right: number;
    bottom: number;
}
/** An image for a picture: its MIME type and base64-encoded bytes, as `PictureDraft` takes them. */
export interface PictureMedia {
    contentType: string;
    mediaBase64: string;
}
export interface PictureReceipt {
    slideId: string;
    shapeId: string;
    crop: PictureCropFractions;
    rect: ShapeRect;
}
/** Alternative text; an absent field stays and an empty string clears it. */
export interface AltTextDraft {
    title?: string;
    description?: string;
    decorative?: boolean;
}
export interface AltTextReceipt {
    slideId: string;
    shapeId: string;
    title: string | null;
    description: string | null;
    decorative: boolean;
}
/** Video or audio. @experimental */
export type MediaFileKind = 'video' | 'audio';
/** When the slideshow starts a media shape: on a click on it, as PowerPoint inserts it, or with the slide. @experimental */
export type MediaPlay = 'onClick' | 'auto';
/**
 * How the slideshow plays a media shape. `volume` is a fraction of full volume; trims are
 * milliseconds cut from the start and the end.
 * @experimental
 */
export interface MediaOptions {
    play: MediaPlay;
    loop: boolean;
    /** The shape shows only while it plays. */
    hideWhenStopped: boolean;
    volume: number;
    muted: boolean;
    trimStartMs: number;
    trimEndMs: number;
}
/** Media options to change; absent fields stay. @experimental */
export type MediaOptionsPatch = Partial<MediaOptions>;
/**
 * A media shape's file and how it plays. `asset` names its bytes for `mediaFile`: a part of the
 * file, or media an edit added; a file linked outside the deck has `link` instead.
 * @experimental
 */
export interface MediaSnapshot {
    kind: MediaFileKind;
    contentType?: string;
    asset?: string;
    link?: string;
    options: MediaOptions;
    /** How long the file plays, when the editor that added it said. */
    durationMs?: number;
    /** An edit added the shape or set its options. */
    edited?: boolean;
}
/**
 * A video or audio file to insert: MP4, WebM, M4V or MOV video, or MP3, M4A, WAV or Ogg audio, of
 * at most `MAX_MEDIA_BYTES`. Without `rect` it is centered on the slide, at the poster's
 * proportions for a video; without `poster` a neutral frame with a play or sound glyph shows.
 * @experimental
 */
export interface MediaDraft {
    name?: string;
    rect?: ShapeRect;
    contentType: string;
    mediaBase64: string;
    poster?: PictureMedia;
    options?: MediaOptionsPatch;
    durationMs?: number;
}
/** @experimental */
export interface MediaReceipt {
    slideId: string;
    shapeId: string;
    options: MediaOptions;
}
/**
 * A colour slot of a theme: dark and light text and background colours, six accents and the
 * link colours.
 * @experimental
 */
export type ThemeColorSlot = 'dk1' | 'lt1' | 'dk2' | 'lt2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink';
/** Headings (`major`) or body (`minor`). @experimental */
export type ThemeFontSlot = 'major' | 'minor';
/**
 * A theme: its name, all twelve colours as `#RRGGBB` and its heading and body typefaces. Names and
 * typefaces hold 1 to 128 characters.
 * @experimental
 */
export type ThemeDefinition = {
    name: string;
    colors: Record<ThemeColorSlot, string>;
    fonts: {
        major: string;
        minor: string;
    };
};
/**
 * A theme the editor ships, with the colours a picker previews it with: background, text and the
 * first four accents.
 * @experimental
 */
export type BuiltinTheme = ThemeDefinition & {
    id: string;
    preview: string[];
};
/** The deck's theme as its first master uses it. @experimental */
export type DeckTheme = ThemeDefinition & {
    partPath: string;
};
/** @experimental */
export interface ThemeReceipt {
    changed: boolean;
    theme: ThemeDefinition;
}
/**
 * A chart's data: one value per category in each series, `null` for a blank point. At most 255
 * series, 10,000 values and 1,024 characters per name or category.
 * @experimental
 */
export interface ChartTable {
    categories: string[];
    series: ChartTableSeries[];
}
/** @experimental */
export interface ChartTableSeries {
    name: string;
    values: (number | null)[];
    /**
     * The chart's series this one keeps, by its place among the chart part's series, so it keeps its
     * formatting; absent for a new series, which copies the series before it.
     */
    source?: number;
}
/**
 * Where a chart's data lives besides the chart: `embedded` in a workbook inside the file, which an
 * edit rewrites; `linked` to a file outside, which an edit leaves alone while the chart's caches
 * change; or `none`.
 * @experimental
 */
export type ChartWorkbook = 'embedded' | 'linked' | 'none';
/**
 * Why a chart's data cannot be edited: scatter, bubble, stock and surface charts (`chartType`),
 * categories on more than one level, no workbook to keep the data, no series, or a session
 * without the file's parts (`noSource`).
 * @experimental
 */
export type ChartDataRefusal = 'chartType' | 'multiLevelCategories' | 'noWorkbook' | 'noSeries' | 'noSource';
/** @experimental */
export interface ChartDataSnapshot {
    slideId: string;
    shapeId: string;
    partPath: string;
    table: ChartTable;
    workbook: ChartWorkbook;
    /** How many series the chart part holds, which a series' `source` indexes. */
    sourceSeries: number;
    /** Absent when the data can be edited. */
    refusal?: ChartDataRefusal;
}
/** @experimental */
export interface ChartDataReceipt {
    slideId: string;
    shapeId: string;
    partPath: string;
    changed: boolean;
}
/** A new table of `rows` by `columns` cells, 1 to 75 each, at `rect` or centered on the slide. */
export interface TableDraft {
    name?: string;
    rect?: ShapeRect;
    rows: number;
    columns: number;
    /** Text per cell, row by row; missing cells stay empty. */
    cells?: string[][];
}
/** Cells from the first row and column to the last, inclusive. */
export interface TableCellRange {
    firstRow: number;
    firstColumn: number;
    lastRow: number;
    lastColumn: number;
}
/** Which edges of a cell range a border edit draws; `none` clears them all. */
export type TableBorderEdges = 'all' | 'outside' | 'inside' | 'none' | 'top' | 'bottom' | 'left' | 'right' | 'insideHorizontal' | 'insideVertical';
/** A border edit: a `#RRGGBB` line, black by default, `widthPt` wide, one point by default. */
export interface TableBorderDraft {
    edges: TableBorderEdges;
    color?: string;
    widthPt?: number;
}
export type TableAxis = 'rows' | 'columns';
/** `a:tblPr` flags a table style reads; absent ones stay. */
export interface TableStyleOptions {
    firstRow?: boolean;
    lastRow?: boolean;
    firstCol?: boolean;
    lastCol?: boolean;
    bandRow?: boolean;
    bandCol?: boolean;
}
export {};

// ---- wasm/generated/pptx_wasm.d.ts ----
/* tslint:disable */
/* eslint-disable */
export interface DecodedFontFace { font: Uint8Array; payload?: Uint8Array; }

export interface ShapeRectPreviewRequest {
    slideId: string;
    shapeId: string;
    x: number;
    y: number;
    width: number;
    height: number;
}


export class PptxDocument {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    acceptProposalJson(args: string): string;
    addAnimationJson(args: string): string;
    addCommentJson(args: string): string;
    addLineJson(args: string): string;
    addMediaJson(args: string): string;
    addPictureJson(args: string): string;
    addSectionJson(args: string): string;
    addShapeJson(args: string): string;
    addTableJson(args: string): string;
    addTextBoxJson(args: string): string;
    addTextBoxProfiledJson(args: string): string;
    addUndoBoundary(): void;
    adoptPeerIdentity(): void;
    /**
     * Anchors a caret offset so that later edits, undo and remote updates move it.
     */
    anchorCaretJson(args: string): string;
    applyBuiltinThemeJson(args: string): string;
    /**
     * Applies a batch all-or-nothing: `{"ok":true,"baseVersion","version","applied","source",
     * "changedSlides","changedStories","receipts"}`.
     */
    applyEditsJson(request: string): string;
    applyThemeJson(args: string): string;
    applyUpdateJson(update: Uint8Array): string;
    arrangeShapesJson(args: string): string;
    bringShapeForwardJson(args: string): string;
    bringShapeToFrontJson(args: string): string;
    builtinThemesJson(): string;
    canRedo(): boolean;
    canUndo(): boolean;
    chartDataJson(args: string): string;
    checkTableEditJson(args: string): void;
    clearUpdateObservation(): void;
    commentFlavorJson(): string;
    commentsJson(): string;
    deleteSlideJson(args: string): string;
    deleteTableColumnJson(args: string): string;
    deleteTableRowJson(args: string): string;
    deleteTextJson(args: string): string;
    deleteTextProfiledJson(args: string): string;
    distributeTableJson(args: string): string;
    /**
     * The session-scoped version token of the committed deck state.
     */
    documentVersion(): string;
    drainUpdateEvent(): Uint8Array;
    duplicateShapesJson(args: string): string;
    duplicateSlideJson(args: string): string;
    encodeDiff(remote_state_vector: Uint8Array): Uint8Array;
    encodeStateAsUpdate(): Uint8Array;
    encodeStateVector(): Uint8Array;
    /**
     * `exportStructuredJson` rendered as Markdown from the same read:
     * `{"ok":true,"version","content":{"markdown","anchors","diagnostics","truncated"}}`.
     */
    exportMarkdownJson(options: string): string;
    /**
     * Structured export of the committed deck: `{"includeHiddenSlides"?,"includeHiddenShapes"?,
     * "includeNotes"?,"includeComments"?,"includeFormatting"?,"maxBlocks"?,"maxBytes"?}` ->
     * `{"ok":true,"version","content"}` or `{"ok":false,"version","failure"}`. Nothing changes.
     */
    exportStructuredJson(options: string): string;
    findAllTextJson(args: string): string;
    /**
     * `{"text","within"?,"limit"?}` -> `{"ok":true,"version","matches","truncated"}`.
     */
    findTextJson(request: string): string;
    formatTextJson(args: string): string;
    groupShapesJson(args: string): string;
    insertParagraphBreakJson(args: string): string;
    insertSlideJson(args: string): string;
    insertSlideProfiledJson(args: string): string;
    insertTableColumnJson(args: string): string;
    insertTableRowJson(args: string): string;
    insertTextJson(args: string): string;
    insertTextProfiledJson(args: string): string;
    listProposalsJson(): string;
    masterView(): boolean;
    materializeMastersJson(): string;
    mediaBytes(part_path: string): Uint8Array;
    mediaFileBytes(args: string): Uint8Array;
    mergeTableCellsJson(args: string): string;
    metafileSvg(part_path: string): Uint8Array | undefined;
    moveAnimationJson(args: string): string;
    moveSectionJson(args: string): string;
    moveShapeJson(args: string): string;
    moveShapeProfiledJson(args: string): string;
    moveSlideJson(args: string): string;
    /**
     * `source` is the file the update was seeded from; when it matches the
     * recorded fingerprint the session keeps its part bytes and can save, and
     * failing to reattach it throws.
     * Any other bytes fall back to the bare update session, whose `saveBytes`
     * fails — joining a room must not depend on carrying the right file.
     */
    static openCollaborativeFromUpdate(update: Uint8Array, client_id: number, source?: Uint8Array | null): PptxDocument;
    /**
     * Opens a session that can exchange updates. It is not marked collaborative until
     * `setCollaborative` is called.
     */
    static openCollaborative(bytes: Uint8Array, client_id: number): PptxDocument;
    static openPeerDeckJson(source: Uint8Array, identity_json: string, initial_update?: Uint8Array | null): PptxDocument;
    static openReplayBaseline(source: Uint8Array, client_id?: number | null, initial_update?: Uint8Array | null): PptxDocument;
    peerHydrationJson(fonts_json: string): string;
    previewProposalJson(args: string): string;
    proposalSlideStripJson(id: string): string;
    proposeJson(args: string): string;
    readCommandContentJson(request: string): string;
    /**
     * `{"slideIds"?}` -> `{"ok":true,"version","slides","stories"}`.
     */
    readContentJson(request: string): string;
    redoJson(): string;
    redoReceiptJson(): string;
    registerPeerFontsJson(fonts_json: string): void;
    rejectProposalJson(args: string): string;
    removeAnimationJson(args: string): string;
    removeCommentJson(args: string): string;
    removeSectionJson(args: string): string;
    removeShapeJson(args: string): string;
    removeShapesJson(args: string): string;
    renameSectionJson(args: string): string;
    replaceAllTextJson(args: string): string;
    replacePictureJson(args: string): string;
    replayJson(envelope: string): string;
    replyToCommentJson(args: string): string;
    resetPictureJson(args: string): string;
    resizeShapeJson(args: string): string;
    /**
     * The current offset of an anchor from `anchorCaretJson`, or `null` once its story is gone.
     */
    resolveCaretAnchorJson(args: string): string;
    /**
     * Serializes the deck back to `.pptx` bytes, edits included.
     */
    saveBytes(): Uint8Array;
    searchTextJson(args: string): string;
    sendShapeBackwardJson(args: string): string;
    sendShapeToBackJson(args: string): string;
    sessionMetadataJson(): string;
    setAnimationJson(args: string): string;
    setChartDataJson(args: string): string;
    setCollaborative(): void;
    setCommentFlavorJson(args: string): string;
    setCommentPositionJson(args: string): string;
    setCommentStatusJson(args: string): string;
    setCommentTextJson(args: string): string;
    setMasterView(on: boolean): void;
    setMediaOptionsJson(args: string): string;
    setParagraphAlignmentJson(args: string): string;
    setParagraphPropertiesJson(args: string): string;
    setPictureCropJson(args: string): string;
    setShapeAdjustJson(args: string): string;
    setShapeAltTextJson(args: string): string;
    setShapeFillJson(args: string): string;
    setShapeRectJson(args: string): string;
    setShapeStrokeJson(args: string): string;
    setShapeTransformsJson(args: string): string;
    setSlideBackgroundJson(args: string): string;
    setSlideHiddenJson(args: string): string;
    setSlideLayoutJson(args: string): string;
    setSlideNotesJson(args: string): string;
    setSlideSizeJson(args: string): string;
    setSlideTransitionJson(args: string): string;
    setStoryParagraphsJson(args: string): string;
    setTableCellBordersJson(args: string): string;
    setTableCellFillJson(args: string): string;
    setTableStyleOptionsJson(args: string): string;
    setTextLinkJson(args: string): string;
    setThemeColorJson(args: string): string;
    setThemeFontJson(args: string): string;
    setUndoCaptureMode(mode: string): void;
    shapeMediaJson(args: string): string;
    slideLayoutMappingJson(args: string): string;
    slideMotionJson(args: string): string;
    snapshotJson(): string;
    splitTableCellJson(args: string): string;
    startUpdateObservation(): void;
    storyFormattingJson(args: string): string;
    storyJson(args: string): string;
    themeFromFileJson(bytes: Uint8Array): string;
    themeJson(): string;
    undoCaptureMode(): string;
    undoJson(): string;
    /**
     * `undoJson` timed at its undo, snapshot and serialize boundaries, as
     * `{"receipt": ..., "profile": {"undoMs", "snapshotMs", "serializeMs"}}`.
     */
    undoProfiledJson(): string;
    undoReceiptJson(): string;
    ungroupShapesJson(args: string): string;
    /**
     * Runs every check of `applyEditsJson`, staging included, without changing anything:
     * `{"ok":true,"baseVersion","wouldApply","previews"}`.
     */
    validateEditsJson(request: string): string;
    validateProposalJson(args: string): string;
    static version(): string;
    readonly clientId: number;
}

export class PptxRenderer {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * `layoutSlideJson` for an export: hit testing keeps the slide it had.
     */
    exportSlideJson(document: PptxDocument, slide_index: number): string;
    hitTestJson(x: number, y: number): string;
    hitTestSlideJson(document: PptxDocument, id: string, x: number, y: number): string;
    layoutProposalDiffSlideByIdJson(document: PptxDocument, id: string, slide_id: string): string;
    layoutProposalDiffSlideJson(document: PptxDocument, id: string, slide_index: number): string;
    layoutProposalSlideJson(document: PptxDocument, id: string, slide_index: number): string;
    layoutSlideJson(document: PptxDocument, slide_index: number): string;
    /**
     * `layoutSlideJson` with its stages timed, returned as
     * `{"layout": ..., "profile": {"scopeMs", "layoutMs", "serializeMs"}}`.
     */
    layoutSlideProfiledJson(document: PptxDocument, slide_index: number): string;
    constructor();
    previewShapeRectJson(document: PptxDocument, request: ShapeRectPreviewRequest): string;
    registerFallbackFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    registerFont(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): number;
    /**
     * Requested faces with optional script coverage buckets, before layout.
     */
    requestedFontFacesJson(document: PptxDocument, slide_id?: string | null): string;
    saveBytes(document: PptxDocument): Uint8Array;
    setActiveSlide(document: PptxDocument, id: string, key: string): boolean;
    /**
     * Enables browser metrics for uncovered characters. Off by default.
     */
    setBrowserCoverageFallback(enabled: boolean): void;
    slideLayoutKey(document: PptxDocument, slide_index: number): string;
    snapshotWithLayoutKeysJson(document: PptxDocument): string;
}

export function compileSlideJson(slide_json: string): string;

/**
 * Decodes one font pack face (codec "zstd" or "woff2t+zstd") with this engine's linked decoder.
 * Returns owned bytes and an optional transformed payload. Non-zstd input passes through.
 * The default output limit is 64 MiB; woff2t decoding is always capped at 64 MiB.
 */
export function decodeFontFace(bytes: Uint8Array, codec: string, dict?: Uint8Array | null, maxOutput?: number | null): DecodedFontFace;

export function decodeTiffPng(data: Uint8Array): Uint8Array;

/**
 * `exportPptxStructuredJson` rendered as Markdown.
 */
export function exportPptxMarkdownJson(data: Uint8Array, options: string): string;

/**
 * Structured export of PPTX bytes as a snapshot, with the options of
 * `PptxDocument.exportStructuredJson`: `{"ok":true,"content"}` or `{"ok":false,"failure"}`.
 * Bytes that are not a readable PPTX throw.
 */
export function exportPptxStructuredJson(data: Uint8Array, options: string): string;

export function parsePptxJson(data: Uint8Array): string;

export function parsePptxJsonWithoutMedia(data: Uint8Array): string;

/**
 * Renders schema-version-1 structured content as Markdown; `options` is `{"maxBytes"?}`.
 */
export function renderPptxMarkdownJson(content: string, options: string): string;

export function rendererVersion(): string;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly __externref_table_alloc: () => number;
    readonly __externref_table_dealloc: (a: number) => void;
    readonly __wbg_pptxdocument_free: (a: number, b: number) => void;
    readonly __wbg_pptxrenderer_free: (a: number, b: number) => void;
    readonly __wbindgen_exn_store: (a: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_start: () => void;
    readonly compileSlideJson: (a: number, b: number) => [number, number, number, number];
    readonly decodeFontFace: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => [number, number, number];
    readonly decodeTiffPng: (a: number, b: number) => [number, number, number, number];
    readonly exportPptxMarkdownJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly exportPptxStructuredJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly memory: WebAssembly.Memory;
    readonly parsePptxJson: (a: number, b: number) => [number, number, number, number];
    readonly parsePptxJsonWithoutMedia: (a: number, b: number) => [number, number, number, number];
    readonly pptxdocument_acceptProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addAnimationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addLineJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addMediaJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addPictureJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addSectionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTableJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTextBoxJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addTextBoxProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_addUndoBoundary: (a: number) => void;
    readonly pptxdocument_adoptPeerIdentity: (a: number) => [number, number];
    readonly pptxdocument_anchorCaretJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyBuiltinThemeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyThemeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_applyUpdateJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_arrangeShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_bringShapeForwardJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_bringShapeToFrontJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_builtinThemesJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_canRedo: (a: number) => number;
    readonly pptxdocument_canUndo: (a: number) => number;
    readonly pptxdocument_chartDataJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_checkTableEditJson: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_clearUpdateObservation: (a: number) => void;
    readonly pptxdocument_clientId: (a: number) => number;
    readonly pptxdocument_commentFlavorJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_commentsJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_deleteSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTableColumnJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTableRowJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_deleteTextProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_distributeTableJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_documentVersion: (a: number) => [number, number];
    readonly pptxdocument_drainUpdateEvent: (a: number) => [number, number];
    readonly pptxdocument_duplicateShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_duplicateSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_encodeDiff: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_encodeStateAsUpdate: (a: number) => [number, number];
    readonly pptxdocument_encodeStateVector: (a: number) => [number, number];
    readonly pptxdocument_exportMarkdownJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_exportStructuredJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_findAllTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_findTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_formatTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_groupShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertParagraphBreakJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertSlideProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTableColumnJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTableRowJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_insertTextProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_listProposalsJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_masterView: (a: number) => number;
    readonly pptxdocument_materializeMastersJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_mediaBytes: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_mediaFileBytes: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_mergeTableCellsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_metafileSvg: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_moveAnimationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveSectionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveShapeProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_moveSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_openCollaborative: (a: number, b: number, c: number) => [number, number, number];
    readonly pptxdocument_openCollaborativeFromUpdate: (a: number, b: number, c: number, d: number, e: number) => [number, number, number];
    readonly pptxdocument_openPeerDeckJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number];
    readonly pptxdocument_openReplayBaseline: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number];
    readonly pptxdocument_peerHydrationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_previewProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_proposalSlideStripJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_proposeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_readCommandContentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_readContentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_redoJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_redoReceiptJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_registerPeerFontsJson: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_rejectProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeAnimationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeSectionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_removeShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_renameSectionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replaceAllTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replacePictureJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replayJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_replyToCommentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resetPictureJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resizeShapeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_resolveCaretAnchorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_saveBytes: (a: number) => [number, number, number, number];
    readonly pptxdocument_searchTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sendShapeBackwardJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sendShapeToBackJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_sessionMetadataJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_setAnimationJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setChartDataJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCollaborative: (a: number) => [number, number];
    readonly pptxdocument_setCommentFlavorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCommentPositionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCommentStatusJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setCommentTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setMasterView: (a: number, b: number) => void;
    readonly pptxdocument_setMediaOptionsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setParagraphAlignmentJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setParagraphPropertiesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setPictureCropJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeAdjustJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeAltTextJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeFillJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeRectJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeStrokeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setShapeTransformsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideBackgroundJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideHiddenJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideLayoutJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideNotesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideSizeJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setSlideTransitionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setStoryParagraphsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setTableCellBordersJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setTableCellFillJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setTableStyleOptionsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setTextLinkJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setThemeColorJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setThemeFontJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_setUndoCaptureMode: (a: number, b: number, c: number) => [number, number];
    readonly pptxdocument_shapeMediaJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_slideLayoutMappingJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_slideMotionJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_snapshotJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_splitTableCellJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_startUpdateObservation: (a: number) => [number, number];
    readonly pptxdocument_storyFormattingJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_storyJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_themeFromFileJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_themeJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_undoCaptureMode: (a: number) => [number, number];
    readonly pptxdocument_undoJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_undoProfiledJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_undoReceiptJson: (a: number) => [number, number, number, number];
    readonly pptxdocument_ungroupShapesJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_validateEditsJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_validateProposalJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxdocument_version: () => [number, number];
    readonly pptxrenderer_exportSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_hitTestSlideJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideByIdJson: (a: number, b: number, c: number, d: number, e: number, f: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalDiffSlideJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutProposalSlideJson: (a: number, b: number, c: number, d: number, e: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_layoutSlideProfiledJson: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_new: () => number;
    readonly pptxrenderer_previewShapeRectJson: (a: number, b: number, c: any) => [number, number, number, number];
    readonly pptxrenderer_registerFallbackFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_registerFont: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => [number, number, number];
    readonly pptxrenderer_requestedFontFacesJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly pptxrenderer_saveBytes: (a: number, b: number) => [number, number, number, number];
    readonly pptxrenderer_setActiveSlide: (a: number, b: number, c: number, d: number, e: number, f: number) => number;
    readonly pptxrenderer_setBrowserCoverageFallback: (a: number, b: number) => void;
    readonly pptxrenderer_slideLayoutKey: (a: number, b: number, c: number) => [number, number, number, number];
    readonly pptxrenderer_snapshotWithLayoutKeysJson: (a: number, b: number) => [number, number, number, number];
    readonly renderPptxMarkdownJson: (a: number, b: number, c: number, d: number) => [number, number, number, number];
    readonly rendererVersion: () => [number, number];
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;

// ---- wasm/loader.d.ts ----
import type { InitInput } from './generated/pptx_wasm.js';
import { type FontDecoder } from '../../../../shared/office-session/fontDecoder';
import type { PptxPngOptions, PptxPngTarget } from './pngOptions';
export type { PptxPngOptions, PptxPngTarget } from './pngOptions';
export declare const decodeFontFace: FontDecoder;
import type { PptxExportOptions, PptxExportResult, PptxMarkdownContent, PptxMarkdownOptions, PptxStructuredContent } from '../structuredExport';
import type { Proposal, ProposalAcceptance, ProposalDiffSlide, ProposalEdit, ProposalPreview, ProposalStripEntry } from '../proposals';
import type { PptxEditRefusal, PptxEditRequest, PptxEditResult, PptxFindRequest, PptxFindResult, PptxReadRequest, PptxReadResult, PptxTextField, PptxValidationResult } from '../edits';
import type { CollaborationReplica, CollaborationUpdateOrigin } from '../collaboration/types';
import type { AnimationDraft, AnimationPatch, AnimationReceipt, SlideMotion, SlideTransitionPatch } from '../types';
import type { CommentDraft, CommentEditor, CommentFlavor, CommentReceipt, CommentSnapshot, PptxReplaceAllReceipt, PptxTextQuery, PptxTextQueryResult, DeckSnapshot, HistoryProfile, HistoryResult, HitTestResult, HyperlinkTarget, ParagraphAlignment, ParagraphPropertiesPatch, PictureDraft, PresetShapeDraft, Profiled, ProfiledLayout, PptxFontFace, PptxCaretAnchor, PptxTextMatch, PptxTextSearchOptions, ShapeAdjustReceipt, ShapeDraft, ShapeFillReceipt, ShapeReceipt, ShapeRect, ShapeStroke, ShapeStrokeReceipt, ShapeTransformEntry, ShapeTransformReceipt, ShapesReceipt, ArrangeMode, ArrangeRelative, LineDraft, ShapeZOrderReceipt, SlideDisplayList, SlideReceipt, StorySnapshot, TextReceipt, TextParagraphDraft, TextStyle, TextStylePatch, TransformReceipt, TableReceipt, AltTextDraft, AltTextReceipt, ChartDataReceipt, ChartDataSnapshot, ChartTable, MediaDraft, MediaOptionsPatch, MediaReceipt, MediaSnapshot, BuiltinTheme, DeckTheme, ThemeColorSlot, ThemeDefinition, ThemeFontSlot, ThemeReceipt, PictureCropFractions, PictureMedia, PictureReceipt, TableAxis, TableBorderDraft, TableCellRange, TableDraft, TableStyleOptions, MasterSummary, SectionReceipt, SectionSnapshot, SlideBackground, SlideBackgroundReceipt, SlideBackgroundSummary, SlideSize, SlideSizeMode, SlideSizeReceipt } from '../types';
export type WasmInitInput = InitInput | Promise<InitInput>;
export interface InspectPresentationOptions {
    includeMedia?: boolean;
}
/**
 * Faces a save lays out text with, in a renderer of its own, so the saved
 * bytes do not depend on the faces earlier renders registered with the handle.
 */
export interface SavePresentationOptions {
    fonts: ReadonlyArray<PptxFontFace>;
    /** Faces drawn only for characters the run's own face has no glyph for. */
    fallbackFonts?: ReadonlyArray<PptxFontFace>;
}
export interface OpenPresentationOptions {
    clientId?: number;
    fonts?: ReadonlyArray<PptxFontFace>;
    /** Faces drawn only for characters the run's own face has no glyph for, e.g. a script's Noto face. */
    fallbackFonts?: ReadonlyArray<PptxFontFace>;
    /**
     * Opens from a collaboration update instead of parsing the file bytes.
     * When the bytes are the file the update was seeded from, the session
     * keeps them and `save()` works; any other bytes open without a source
     * and `save()` throws.
     */
    initialUpdate?: Uint8Array;
    /** @internal Retains the source bytes for `fork()` and `layouts()`; worker sessions pass false. */
    retainSource?: boolean;
}
export type UndoCaptureMode = 'auto' | 'manual';
export interface PresentationHistoryReceipt {
    applied: boolean;
    changedSlideIds: string[];
    deckSizeChanged: boolean;
    slideOrderChanged: boolean;
}
export type PresentationCommandReadResult = Extract<PptxReadResult, {
    ok: false;
}> | (Extract<PptxReadResult, {
    ok: true;
}> & {
    sources: {
        storyId: string;
        paragraphs: {
            paragraphId: string;
            text: string;
            fields: PptxTextField[];
            editable: boolean;
        }[];
    }[];
});
export interface PresentationHandle extends CollaborationReplica {
    /**
     * Draws a slide as PNG bytes with the editor's painter on a canvas, with the
     * faces layout measured with. Rejects with `PngExportError` rather than
     * paint a substitute font, and where no canvas exists names
     * `@betteroffice/pptx-native`.
     */
    renderPng(target: PptxPngTarget, options?: PptxPngOptions): Promise<Uint8Array>;
    isProposalsAvailable(): boolean;
    propose(agentId: string, note: string | null, edits: readonly ProposalEdit[]): Proposal;
    listProposals(): Proposal[];
    previewProposal(id: string): ProposalPreview;
    layoutProposalSlide(id: string, slideIndex: number): SlideDisplayList;
    layoutProposalDiffSlide(id: string, slideIndex: number): ProposalDiffSlide;
    layoutProposalDiffSlideById(id: string, slideId: string): ProposalDiffSlide;
    proposalSlideStrip(id: string): ProposalStripEntry[];
    acceptProposal(id: string, options?: {
        force?: boolean;
    }): ProposalAcceptance;
    rejectProposal(id: string): boolean;
    readonly clientId: number;
    fork(): PresentationHandle;
    /** Joins a shared session: table row and column insert/delete are refused from now on. Call it before the first edit on a handle that joins a shared session. */
    setCollaborative(): void;
    isCollaborative(): boolean;
    layouts(): Array<{
        id: string;
        name: string | null;
        type: string | null;
        masterId: string | null;
        placeholders: Array<{
            id: string;
            name: string;
            type: string | null;
            idx: number | null;
        }>;
    }>;
    snapshot(): DeckSnapshot;
    story(storyId: string): StorySnapshot;
    /** Anchors the UTF-16 caret `index` of a story so later edits move it along. */
    anchorCaret(storyId: string, index: number): PptxCaretAnchor;
    /** The anchor's current offset, or `null` once its story is gone. */
    resolveCaretAnchor(anchor: PptxCaretAnchor): number | null;
    /**
     * The session-scoped version token. It changes with every committed change, local or remote,
     * undo and redo included; compare tokens only within this session.
     */
    version(): string;
    /** Slides and their stories' text, with the version they were read at. */
    readContent(request?: PptxReadRequest): PptxReadResult;
    readCommandContent(request?: PptxReadRequest): PresentationCommandReadResult;
    historyStep(direction: 'undo' | 'redo'): PresentationHistoryReceipt;
    /** Exact, case-sensitive, paragraph-local search; overlapping matches count separately. */
    findText(request: PptxFindRequest): PptxFindResult;
    /**
     * Structured slide content with the version it was read at, read from committed state: pending
     * editor input is not flushed and nothing changes. Option refusals are returned; malformed
     * options throw.
     */
    exportStructured(options?: PptxExportOptions): PptxExportResult<PptxStructuredContent>;
    /** `exportStructured` rendered as Markdown from the same read. */
    exportMarkdown(options?: PptxExportOptions): PptxExportResult<PptxMarkdownContent>;
    /** Runs every check of `applyEdits`, staging included, without changing anything. */
    validateEdits(request: PptxEditRequest): PptxValidationResult;
    /**
     * Applies every step or none against `expectVersion`, as one transaction, one update and, for
     * `history: 'separate'`, one undo step. Policy failures are returned; malformed requests throw.
     */
    applyEdits(request: PptxEditRequest): PptxEditResult;
    /** Literal search in slide order. */
    searchText(query: string, options?: PptxTextSearchOptions): PptxTextMatch[];
    /**
     * Every occurrence of `query` in the slides' text, tables and notes, with the text around it,
     * at most `limit` (10,000 by default and at most). Ignores case unless `query.matchCase` is
     * true, unlike `findText`, which matches case by default.
     * @experimental
     */
    findAllText(query: PptxTextQuery, options?: {
        limit?: number;
    }): PptxTextQueryResult;
    /**
     * Replaces every occurrence of `query` a replacement can change, as one change and one undo
     * step; an empty `replacement` deletes them. Ignores case unless `query.matchCase` is true.
     * @experimental
     */
    replaceAllText(query: PptxTextQuery, replacement: string): ({
        ok: true;
    } & PptxReplaceAllReceipt) | PptxEditRefusal;
    registerFont(face: PptxFontFace): number;
    /** Registers a face drawn only where a run's own face has no glyph. */
    registerFallbackFont(face: PptxFontFace): number;
    /** Gives PNG export the complete bytes of a family layout measured with only part of. */
    replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: {
        id: number;
        bold?: boolean;
        italic?: boolean;
    }) => boolean): void;
    layoutSlide(slideIndex: number): SlideDisplayList;
    /** `layoutSlide` with scope, layout and serialize time measured inside the renderer. */
    layoutSlideProfiled(slideIndex: number): ProfiledLayout;
    hitTest(x: number, y: number): HitTestResult | null;
    mediaBytes(partPath: string): Uint8Array;
    metafileSvg(partPath: string): Uint8Array | undefined;
    /**
     * serialize the presentation back to .pptx bytes, edits included. Normal
     * autofit text the edits changed is fitted with the registered faces, or
     * with `options.fonts` alone when given.
     */
    save(options?: SavePresentationOptions): Uint8Array;
    insertText(storyId: string, index: number, text: string, style?: TextStyle): TextReceipt;
    /** `insertText` with the boundary's stage timings attached. */
    insertTextProfiled(storyId: string, index: number, text: string, style?: TextStyle): Profiled<TextReceipt>;
    deleteText(storyId: string, start: number, end: number): TextReceipt;
    deleteTextProfiled(storyId: string, start: number, end: number): Profiled<TextReceipt>;
    formatText(storyId: string, start: number, end: number, patch: TextStylePatch): TextReceipt;
    setStoryParagraphs(storyId: string, paragraphs: readonly TextParagraphDraft[]): StorySnapshot;
    insertParagraphBreak(storyId: string, index: number): TextReceipt;
    /** Sets the alignment of every paragraph the range touches; `null` restores
     *  the inherited value. */
    setParagraphAlignment(storyId: string, start: number, end: number, alignment: ParagraphAlignment | null): TextReceipt;
    /** Sets list markers, list levels and spacing on every paragraph the range touches. */
    setParagraphProperties(storyId: string, start: number, end: number, properties: ParagraphPropertiesPatch): TextReceipt;
    /** Links the range's text to an address or a slide; `null` removes its links, the file's too. */
    setTextLink(storyId: string, start: number, end: number, link: HyperlinkTarget | null): TextReceipt;
    insertTableRow(slideId: string, shapeId: string, index: number, position: 'before' | 'after', cells?: readonly string[]): TableReceipt;
    deleteTableRow(slideId: string, shapeId: string, index: number): TableReceipt;
    insertTableColumn(slideId: string, shapeId: string, index: number, position: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy'): TableReceipt;
    deleteTableColumn(slideId: string, shapeId: string, index: number): TableReceipt;
    /** Adds a table on top of the slide; one undo step. */
    addTable(slideId: string, draft: TableDraft): ShapeReceipt;
    /** A solid `#RRGGBB` fill on the range's cells, grown to whole merges; `null` gives them no fill. */
    setTableCellFill(slideId: string, shapeId: string, range: TableCellRange, color: string | null): TableReceipt;
    /** Draws or clears borders on the edges of a range of cells. */
    setTableCellBorders(slideId: string, shapeId: string, range: TableCellRange, border: TableBorderDraft): TableReceipt;
    /** Merges the range, grown to whole merges, moving its text into its first cell. */
    mergeTableCells(slideId: string, shapeId: string, range: TableCellRange): TableReceipt;
    /** Splits the merged cell covering `row`, `column` back into its cells. */
    splitTableCell(slideId: string, shapeId: string, row: number, column: number): TableReceipt;
    /** Gives the rows or columns of `range`, or of the whole table, the same size. */
    distributeTable(slideId: string, shapeId: string, axis: TableAxis, range?: TableCellRange): TableReceipt;
    /** Turns the table style's header and total rows, first and last columns and bands on or off. */
    setTableStyleOptions(slideId: string, shapeId: string, options: TableStyleOptions): TableReceipt;
    /** Crops a picture by fractions of its image, moving its frame so the image stays in place. */
    setPictureCrop(slideId: string, shapeId: string, crop: PictureCropFractions): PictureReceipt;
    /** Puts a new image in a picture's frame, cropped around its center to fill it. */
    replacePicture(slideId: string, shapeId: string, media: PictureMedia): PictureReceipt;
    /** Shows a picture's whole image again; with `size`, at its own size fitted to the slide. */
    resetPicture(slideId: string, shapeId: string, size?: boolean): PictureReceipt;
    /** Sets a shape's alternative text; absent fields stay and empty strings clear them. */
    setShapeAltText(slideId: string, shapeId: string, altText: AltTextDraft): AltTextReceipt;
    /** Inserts a video or audio file on top of the slide as a picture that plays it, as one change. */
    addMedia(slideId: string, draft: MediaDraft): MediaReceipt;
    /** Changes how the slideshow plays a media shape, as one change. */
    setMediaOptions(slideId: string, shapeId: string, options: MediaOptionsPatch): MediaReceipt;
    /** The media a shape plays. */
    shapeMedia(slideId: string, shapeId: string): MediaSnapshot;
    /** The bytes of a media shape's `asset`. */
    mediaFile(asset: string): Uint8Array;
    /** The deck's theme as its first master uses it. */
    theme(): DeckTheme;
    /** The themes the editor ships. */
    builtinThemes(): BuiltinTheme[];
    /** The theme of the first master of a deck or template, from its bytes. */
    themeFromFile(bytes: Uint8Array): ThemeDefinition;
    /** Gives every master `theme`'s colours, fonts and name as one change. */
    applyTheme(theme: ThemeDefinition): ThemeReceipt;
    /** Applies a built-in theme by id. */
    applyBuiltinTheme(id: string): ThemeReceipt;
    /** Sets one colour of the deck's theme. */
    setThemeColor(slot: ThemeColorSlot, color: string): ThemeReceipt;
    /** Sets the theme's heading or body typeface. */
    setThemeFont(slot: ThemeFontSlot, typeface: string): ThemeReceipt;
    /** A chart's data, where its workbook lives and why it cannot be edited, if it cannot. */
    chartData(slideId: string, shapeId: string): ChartDataSnapshot;
    /** Replaces a chart's data as one change: its caches and, when in the file, its workbook at save. */
    setChartData(slideId: string, shapeId: string, table: ChartTable): ChartDataReceipt;
    /** Throws the refusal the matching table edit would throw, without changing the deck. */
    checkTableEdit(method: 'insertTableRow' | 'deleteTableRow' | 'insertTableColumn' | 'deleteTableColumn', slideId: string, shapeId: string, index: number, position?: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy'): void;
    insertSlide(index: number, layoutPartPath?: string, options?: {
        instantiatePlaceholders?: boolean;
    }): SlideReceipt;
    insertSlideProfiled(index: number, layoutPartPath?: string, options?: {
        instantiatePlaceholders?: boolean;
    }): Profiled<SlideReceipt>;
    duplicateSlide(slideId: string, toIndex: number): SlideReceipt;
    deleteSlide(slideId: string): SlideReceipt;
    /**
     * Moves a slide to `toIndex`; in section `sectionId` when given, `toIndex` lying within it once
     * the slide has left its place, its start included, so a slide can open a later section or fill
     * an empty one. Without it the slide joins the section of the slide before it.
     */
    moveSlide(slideId: string, toIndex: number, sectionId?: string): SlideReceipt;
    /**
     * Moves the slides as one block, in deck order, so the first lands at `toIndex` of the
     * resulting deck, in section `sectionId` when given. One undo step; receipts only for slides
     * that moved.
     */
    moveSlides(slideIds: readonly string[], toIndex: number, sectionId?: string): SlideReceipt[];
    /** Copies the slides, in deck order, right after the last of them. One undo step. */
    duplicateSlides(slideIds: readonly string[]): SlideReceipt[];
    /** Deletes the slides. One undo step. Refuses to delete every slide. */
    deleteSlides(slideIds: readonly string[]): SlideReceipt[];
    /** Sets a slide's speaker notes; empty text clears them. */
    setSlideNotes(slideId: string, text: string): void;
    setSlideLayout(slideId: string, layoutId: string, mapping?: Array<[string, string]>): void;
    /**
     * Puts the slides on a layout of their master, each slide's placeholders onto the layout's of
     * the same kind. One undo step.
     */
    setSlidesLayout(slideIds: readonly string[], layoutPartPath: string): void;
    /** Hides a slide from the slideshow, or shows it again; `false` when it already was so. */
    setSlideHidden(slideId: string, hidden: boolean): boolean;
    /** Hides or shows the slides. One undo step. */
    setSlidesHidden(slideIds: readonly string[], hidden: boolean): boolean[];
    /** Sets a slide's background: a fill, an image stretched over it, or its layout's. */
    setSlideBackground(slideId: string, background: SlideBackground): SlideBackgroundReceipt;
    /** Sets the slides' background. One undo step. */
    setSlidesBackground(slideIds: readonly string[], background: SlideBackground): SlideBackgroundReceipt[];
    /**
     * Starts a section at a slide; in a deck without sections the slides before it go to a first
     * section named `firstName`, `Default Section` when omitted.
     */
    addSection(beforeSlideId: string, name: string, firstName?: string): SectionReceipt;
    renameSection(sectionId: string, name: string): SectionReceipt;
    /** Removes a section and keeps its slides, which join the section before it, or the next. */
    removeSection(sectionId: string): SectionReceipt;
    /** Moves a section and its slides so it becomes section `toIndex`. */
    moveSection(sectionId: string, toIndex: number): SectionReceipt;
    /** Resizes the slides, scaling what slides, layouts and masters hold to fit unless `mode` is `keep`. */
    setSlideSize(size: SlideSize, mode?: SlideSizeMode): SlideSizeReceipt;
    /** Puts the masters and layouts into the live model, so their shapes take edits; `false` when they already were. */
    materializeMasters(): boolean;
    /** A slide's transition, its effects and the shapes inside each animated group, for a slideshow. */
    slideMotion(slideId: string): SlideMotion;
    /** Changes the fields of a slide's transition `patch` names; `false` when it already was so. */
    setSlideTransition(slideId: string, patch: SlideTransitionPatch): boolean;
    /** Changes the transition of the slides. One undo step. */
    setSlidesTransition(slideIds: readonly string[], patch: SlideTransitionPatch): boolean[];
    /** Adds an effect on a shape at the top of the slide, last in its sequence or at `draft.index`. */
    addAnimation(slideId: string, draft: AnimationDraft): AnimationReceipt;
    /** Changes one effect's settings; `false` when it already was so. */
    setAnimation(slideId: string, animationId: string, patch: AnimationPatch): boolean;
    /** Removes one effect from the slide's sequence. */
    removeAnimation(slideId: string, animationId: string): boolean;
    /** Moves one effect to `toIndex` of the slide's sequence; `false` when it is already there. */
    moveAnimation(slideId: string, animationId: string, toIndex: number): boolean;
    /** Lists the masters and layouts in place of the slides in metadata, snapshots and slide-indexed drawing. */
    setMasterView(on: boolean): void;
    masterView(): boolean;
    addTextBox(slideId: string, draft: ShapeDraft): ShapeReceipt;
    addTextBoxProfiled(slideId: string, draft: ShapeDraft): Profiled<ShapeReceipt>;
    addShape(slideId: string, draft: PresetShapeDraft): ShapeReceipt;
    addPicture(slideId: string, draft: PictureDraft): ShapeReceipt;
    setShapeFill(slideId: string, shapeId: string, color: string | null): ShapeFillReceipt;
    setShapeStroke(slideId: string, shapeId: string, stroke: ShapeStroke): ShapeStrokeReceipt;
    setShapeAdjust(slideId: string, shapeId: string, adjustments: Record<string, number>): ShapeAdjustReceipt;
    removeShape(slideId: string, shapeId: string): ShapeReceipt;
    /** Sets the rectangle, rotation, flips or aspect lock of shapes, also inside groups. One undo step. */
    setShapeTransforms(slideId: string, entries: readonly ShapeTransformEntry[]): ShapeTransformReceipt;
    /**
     * Aligns or distributes top-level shapes: against the slide for one shape and the shapes' own box for
     * several, unless `relative` says otherwise. Distributing within the shapes needs three.
     */
    arrangeShapes(slideId: string, shapeIds: readonly string[], mode: ArrangeMode, relative?: ArrangeRelative): ShapeTransformReceipt;
    /** Groups two or more top-level shapes where the topmost of them was; they keep where they draw. */
    groupShapes(slideId: string, shapeIds: readonly string[]): ShapeReceipt;
    /** Replaces top-level groups by their children, which keep where they draw. */
    ungroupShapes(slideId: string, shapeIds: readonly string[]): ShapesReceipt;
    /** Removes shapes, top-level or inside groups. One undo step. */
    removeShapes(slideId: string, shapeIds: readonly string[]): ShapesReceipt;
    /** Copies top-level shapes with their text and children on top of the slide, moved by `dx`, `dy` EMU. */
    duplicateShapes(slideId: string, shapeIds: readonly string[], dx: number, dy: number): ShapesReceipt;
    /** Draws a straight line, saved as a connector. */
    addLine(slideId: string, draft: LineDraft): ShapeReceipt;
    /** Moves a shape to the top of its slide's paint order (drawn last). */
    bringShapeToFront(slideId: string, shapeId: string): ShapeZOrderReceipt;
    /** Moves a shape to the bottom of its slide's paint order (drawn first). */
    sendShapeToBack(slideId: string, shapeId: string): ShapeZOrderReceipt;
    /** Swaps a shape one step later in its slide's paint order. */
    bringShapeForward(slideId: string, shapeId: string): ShapeZOrderReceipt;
    /** Swaps a shape one step earlier in its slide's paint order. */
    sendShapeBackward(slideId: string, shapeId: string): ShapeZOrderReceipt;
    /** Adds a slide comment at a point, in EMU, or on a shape of the slide. */
    addComment(slideId: string, comment: CommentDraft): CommentReceipt;
    /**
     * `addComment`, first giving a deck without comments modern threads, which can be resolved.
     * One undo step.
     */
    startCommentThread(slideId: string, comment: CommentDraft): CommentReceipt;
    /**
     * Replaces a comment's or reply's text; with `editor`, only when the comment names it as its
     * author, the same name and initials.
     */
    setCommentText(commentId: string, text: string, editor?: CommentEditor): CommentReceipt;
    /** Replies to a root comment in either flavor. */
    replyToComment(commentId: string, reply: {
        author: string;
        initials?: string;
        text: string;
        created: string;
    }): CommentReceipt;
    /** Resolves or reopens a modern comment. */
    setCommentStatus(commentId: string, resolved: boolean): CommentReceipt;
    /** Moves a root comment on its slide; coordinates are safe integer EMU. */
    setCommentPosition(commentId: string, position: {
        xEmu: number;
        yEmu: number;
    }): CommentReceipt;
    removeComment(commentId: string): CommentReceipt;
    /** Only legal while the deck has no comments. */
    setCommentFlavor(flavor: CommentFlavor): CommentFlavor;
    comments(): CommentSnapshot[];
    /** Legacy comments or modern threads; only modern ones can be resolved. */
    commentFlavor(): CommentFlavor;
    moveShape(slideId: string, shapeId: string, x: number, y: number): TransformReceipt;
    moveShapeProfiled(slideId: string, shapeId: string, x: number, y: number): Profiled<TransformReceipt>;
    resizeShape(slideId: string, shapeId: string, width: number, height: number): TransformReceipt;
    setShapeRect(slideId: string, shapeId: string, rect: ShapeRect): TransformReceipt;
    canUndo(): boolean;
    canRedo(): boolean;
    undoCaptureMode(): UndoCaptureMode;
    setUndoCaptureMode(mode: UndoCaptureMode): void;
    addUndoBoundary(): void;
    undo(): HistoryResult;
    /** `undo` with undo, snapshot and serialize time measured at the boundary. */
    undoProfiled(): Profiled<HistoryResult, HistoryProfile>;
    redo(): HistoryResult;
    encodeStateVector(): Uint8Array;
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
    encodeDiff(remoteStateVector: Uint8Array): Uint8Array;
    applyUpdate(update: Uint8Array): DeckSnapshot;
    onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
    dispose(): void;
}
/** @internal */
export declare class PresentationPeerError extends Error {
    readonly code: string;
    constructor(code: string, message: string);
}
declare const replayMethods: readonly ["insertText", "deleteText", "formatText", "setStoryParagraphs", "insertParagraphBreak", "setParagraphAlignment", "setParagraphProperties", "setTextLink", "insertTableRow", "deleteTableRow", "insertTableColumn", "deleteTableColumn", "addTable", "setTableCellFill", "setTableCellBorders", "mergeTableCells", "splitTableCell", "distributeTable", "setTableStyleOptions", "setPictureCrop", "replacePicture", "resetPicture", "setShapeAltText", "setChartData", "applyTheme", "applyBuiltinTheme", "setThemeColor", "setThemeFont", "addMedia", "setMediaOptions", "insertSlide", "duplicateSlide", "deleteSlide", "moveSlide", "setSlideNotes", "setSlideLayout", "addTextBox", "addShape", "addPicture", "setSlideHidden", "setSlideBackground", "addSection", "renameSection", "removeSection", "moveSection", "setSlideSize", "materializeMasters", "setSlideTransition", "addAnimation", "setAnimation", "removeAnimation", "moveAnimation", "removeShape", "moveShape", "resizeShape", "setShapeRect", "setShapeFill", "setShapeStroke", "setShapeAdjust", "setShapeTransforms", "arrangeShapes", "groupShapes", "ungroupShapes", "removeShapes", "duplicateShapes", "addLine", "bringShapeToFront", "sendShapeToBack", "bringShapeForward", "sendShapeBackward", "addComment", "replyToComment", "setCommentStatus", "setCommentPosition", "removeComment", "setCommentFlavor", "setCommentText", "replaceAllText", "propose", "acceptProposal", "rejectProposal", "applyEdits", "addUndoBoundary", "undo", "redo"];
/** @internal */
export type PresentationReplayOp = {
    [K in typeof replayMethods[number]]: {
        method: K;
        args: Parameters<PresentationHandle[K]>;
    };
}[typeof replayMethods[number]];
/** @internal */
export interface PresentationReplayOutcome {
    result: unknown;
    applied: boolean;
    changedTargets: string[];
    canUndo: boolean;
    canRedo: boolean;
}
/** @internal */
export interface PresentationReplayEnvelope {
    sequence: number;
    baseVersion: string;
    op: PresentationReplayOp;
    expectedOutcome?: PresentationReplayOutcome | null;
}
/** @internal */
export interface PresentationReplayReply {
    sequence: number;
    revision: number;
    version: string;
    engineVersion: string;
    consumed: boolean;
    outcome: PresentationReplayOutcome;
}
/** @internal */
export type PresentationPeerHandle = Pick<PresentationHandle, 'clientId' | 'snapshot' | 'story' | 'anchorCaret' | 'resolveCaretAnchor' | 'version' | 'readContent' | 'findText' | 'exportStructured' | 'exportMarkdown' | 'validateEdits' | 'searchText' | 'isProposalsAvailable' | 'listProposals' | 'previewProposal' | 'layoutProposalSlide' | 'layoutProposalDiffSlide' | 'layoutProposalDiffSlideById' | 'proposalSlideStrip' | 'layoutSlide' | 'renderPng' | 'hitTest' | 'mediaBytes' | 'metafileSvg' | 'save' | 'canUndo' | 'canRedo' | 'undoCaptureMode' | 'onUpdate' | 'dispose'>;
/** @internal */
export declare function openPresentationReplayBaseline(bytes: Uint8Array, options?: OpenPresentationOptions): PresentationPeerHandle;
/** @internal */
export declare function openPresentationPeerDeck(bytes: Uint8Array, identity: string, options?: Omit<OpenPresentationOptions, 'clientId'>): PresentationPeerHandle;
/** @internal */
export declare function registerPresentationPeerFonts(handle: PresentationPeerHandle): Promise<void>;
/** @internal */
export declare function adoptPresentationPeerIdentity(handle: PresentationPeerHandle): void;
/** @internal */
export declare function presentationPeerHydration(handle: PresentationPeerHandle): string;
/** @internal */
export declare function presentationPeerMetadata(handle: PresentationPeerHandle): PresentationMetadata;
/** @internal */
export declare function presentationPeerDisplayListJson(handle: PresentationPeerHandle, slideIndex: number): string;
/** @internal */
export declare function replayPresentation(handle: PresentationPeerHandle, envelope: PresentationReplayEnvelope, captured?: (reply: PresentationReplayReply) => void): PresentationReplayReply;
type PresentationMetadata = {
    slides: {
        id: string;
        index: number;
        name: string | null;
        layoutPartPath: string | null;
        hidden?: boolean;
        sectionId?: string;
        background?: SlideBackgroundSummary;
    }[];
    layouts?: {
        partPath: string;
        name: string | null;
        layoutType: string | null;
        masterPartPath?: string | null;
    }[];
    size: {
        width: number;
        height: number;
    };
    sizeType?: string;
    sections?: SectionSnapshot[];
    masters?: MasterSummary[];
    /** `slides` lists the masters and layouts. */
    masterView?: boolean;
};
type PptxStoryFormattingTarget = {
    slideId: string;
    shapeId: string;
    storyId: string;
};
export declare function presentationStoryFormatting(handle: PresentationHandle, target: PptxStoryFormattingTarget): StorySnapshot;
export declare function presentationDeleteTextJoiningParagraphs(handle: PresentationHandle, storyId: string, start: number, end: number): TextReceipt;
export declare function presentationMetadata(handle: PresentationHandle): PresentationMetadata;
/** @experimental */
export declare function presentationDisplayListJson(handle: PresentationHandle, slideIndex: number): string;
/** @internal Renders one tentative shape rectangle without changing the presentation. */
export declare function presentationShapeRectPreview(handle: PresentationHandle, slideId: string, shapeId: string, rect: ShapeRect): SlideDisplayList;
export declare function isProposalsAvailable(): boolean;
export declare function initWasm(input?: WasmInitInput): Promise<void>;
export declare function isWasmAvailable(): boolean;
export declare function wasmVersion(): string;
export declare function inspectPresentation(bytes: Uint8Array, options?: InspectPresentationOptions): unknown;
/**
 * Exports PPTX bytes as structured content whose anchors address the returned snapshot. No
 * session, DOM or font is involved. Throws `PptxExportError` for refused options and an `Error`
 * for bytes that are not a readable PPTX.
 */
export declare function exportPptxStructured(bytes: Uint8Array, options?: PptxExportOptions): Promise<PptxStructuredContent>;
/** `exportPptxStructured` rendered as Markdown with anchor markers. */
export declare function exportPptxMarkdown(bytes: Uint8Array, options?: PptxExportOptions): Promise<PptxMarkdownContent>;
/**
 * Renders structured content (schema version 1) as Markdown. Content the renderer cannot trust
 * refuses with `invalid-content`.
 */
export declare function renderPptxMarkdown(content: PptxStructuredContent, options?: PptxMarkdownOptions): Promise<PptxMarkdownContent>;
export declare function decodeTiffImage(bytes: Uint8Array): Uint8Array;
export declare function openPresentation(bytes: Uint8Array, options?: OpenPresentationOptions): PresentationHandle;

// ---- wasm/pngOptions.d.ts ----
import type { PptxFontFace } from '../types';
/** What `renderPng` draws: a slide by zero-based index or by its ID. */
export type PptxPngTarget = {
    slide: number | string;
};
export interface PptxPngOptions {
    /** Device pixels per slide pixel. Defaults to 1. */
    scale?: number;
    /** `'slide'` (default) paints white under the slide, as the editor shows it; `'transparent'` nothing; or a `#rrggbb` color. */
    background?: 'slide' | 'transparent' | `#${string}`;
    /** Scratch pixels every shadow on the slide may blur between them. */
    maxShadowPixels?: number;
    signal?: AbortSignal;
    /**
     * Faces to paint with besides those the presentation registered, matched by
     * family and style. One that fails to load rejects with `PngExportError`
     * `font-unavailable`.
     */
    fonts?: ReadonlyArray<PptxFontFace>;
}

// ---- worker.d.ts ----
/** @internal */
export { DEFAULT_EDITOR_TEXT_STYLE, effectiveStyleFromSelection, selectionFormattingFromStory, storyFormattingFromStory, } from './textFormatting';
/** @internal */
export type { EffectiveTextStyle, SelectionTextFormatting } from './textFormatting';
/** @internal */
export { presentationMetadata, presentationStoryFormatting } from './wasm/loader';
/** @internal */
export { browserFrameImages } from './render/browserFrameImages';
export { decodeBrowserPresentationImage } from './render/browserImage';
/** @experimental */
export { createPptxWorkerEditorSession } from './session/editorSession';
export { preparePresentationFontDecoder } from './session/fontWorker';
/** @experimental */
export type { PptxWorkerEditorOptions, PptxWorkerEditorRecovery, PptxWorkerEditorSession, PptxWorkerEditorStage, PptxWorkerEditorState, } from './session/editorSession';
/** @experimental */
export type { PptxWorkerEditorAccess, PptxWorkerEditorInteractionAccess } from './session/editPeer';
/** @experimental */
export type { PptxWorkerEditorFrame, PptxWorkerEditorOperation, PptxWorkerEditorReply, } from './session/replay';
/** @experimental */
export { PptxPeerHydrationError, PptxPeerNotReadyError, PptxWorkerEditorCollaborationError, PptxWorkerEditorDisposedError, PptxWorkerEditorFailedError, } from './session/peerHydrationError';
/** @experimental */
export { openPresentationSession } from './session/client';
/** @experimental */
export type { OpenPresentationSessionOptions, PresentationSession } from './session/client';
/** @experimental */
export type { PresentationFrame, PresentationSessionEvents, PresentationSessionFont, PresentationSessionMethods, PresentationSessionOpenOptions, PresentationSessionState, PresentationSlideLayoutSummary, PresentationSlideSummary, } from './session/methods';
/** @internal */
export { createPresentationCommandClient } from './session/commandClient';
/** @internal */
export { createPptxWorkerSession, PptxWorkerUnsupportedError } from './session/commandSession';
/** @internal */
export type { PptxWorkerSession, PptxWorkerSessionOptions } from './session/commandSession';
/** @internal */
export { presentationSharedInputs } from './session/commandSharedInput';
/** @internal */
export { CommandOutcomeUnknown, PptxResourceLimitError, PRESENTATION_COMMAND_ADMISSION, PRESENTATION_COMMAND_METHODS, PRESENTATION_COMMAND_MUTATIONS } from './session/commandProtocol';
/** @internal */
export { frameAssetIds } from './session/frame';
/** @internal */
export { decodeCommandDisplayList, indexGeometry, indexHitGeometry, findLine, transformedRect, selectionGeometry, hitGeometry, navigateGeometry } from './session/commandGeometry';
/** @internal */
export type { CommandRect, CommandGeometryLine, CommandGeometryIndex, CommandHitGeometryIndex } from './session/commandGeometry';
/** @internal */
export type { PresentationCommandMutationMethods, PresentationCommandMutation, PresentationCommandAccessMethods, PresentationCommandAccessMethod, PresentationCommandAccessResult, PresentationCommandAck, PresentationCommandBasis, PresentationCommandClient, PresentationCommandEditState, PresentationCommandEnvelope, PresentationCommandEvents, PresentationCommandFailure, PresentationCommandFence, PresentationCommandFrame, PresentationCommandFrameTag, PresentationCommandMotion, PresentationCommandIdentity, PresentationCommandInput, PresentationCommandIntent, PresentationCommandKind, PresentationCommandMethods, PresentationCommandOpenOptions, PresentationCommandOpenResult, PresentationCommandOutcome, PresentationCommandPayloads, PresentationCommandReadResult, PresentationCommandRefusalReason, PresentationCommandSaveResult, PresentationCommandSelection, PresentationCommandSelected, PresentationCommandObjectSelection, PresentationCommandObjectMember, PresentationCommandParentSpace, PresentationCommandArrangementState, PresentationCommandArrangedShape, PresentationCommandObjectTarget, PresentationCommandResizeHandle, PresentationCommandSelectionReference, PresentationCommandTextInput, PresentationRichParagraph, PresentationRichRun, PresentationCommandThumbnailRequest, PresentationCommandThumbnailResult, PresentationCommandToolbarContext, PresentationCommandTableCell, PresentationCommandTableState, PresentationCommandPictureState, PresentationCommandAltTextState, PresentationCommandChartState, } from './session/commandProtocol';
/** @internal */
export { presentationCollaborationPipes } from './session/commandCollaboration';
/** @internal */
export { ownRotation, parentPoint, parentVector, slideBox, uprightSpace } from './session/commandParentSpace';
