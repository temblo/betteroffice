import { upgradeExportFaces } from './exportFaces';
import initWasmModule, {
  decodeFontFace as decodePackedFontFace,
  decodeTiffPng,
  engineKind,
  exportPptxMarkdownJson,
  exportPptxStructuredJson,
  parsePptxJson,
  parsePptxJsonWithoutMedia,
  PptxDocument,
  PptxRenderer,
  renderPptxMarkdownJson,
  rendererVersion,
} from './engine';
import type { InitInput } from './generated/pptx_wasm.js';
import { wasmAssetUrl } from './asset';
import { packagedWasmError, packagedWasmInput } from '../../../../shared/office-session/readWasmAsset';
import { copyDecodedFace, fontBytes, type FontDecoder } from '../../../../shared/office-session/fontDecoder';
import type { PngFontFace } from '../../../../shared/office-session/pngFonts';
import { metafileImageBytes } from '../render/browserImage';
import { MAX_TIFF_BYTES, isTiff } from '../../../../shared/media';
import { releasePng, renderPng as renderEnginePng } from './enginePng';
import { exportPictureBytes } from '../render/png';
import type { PptxPngOptions, PptxPngTarget } from './pngOptions';
export type { PptxPngOptions, PptxPngTarget } from './pngOptions';
import { frameAssetIds } from '../session/frame';
import { presentationContexts } from './presentationContext';

export const decodeFontFace: FontDecoder = async (bytes, { codec, dict, maxOutput }) => {
  await initWasm();
  return copyDecodedFace(decodePackedFontFace(fontBytes(bytes), codec,
    dict === undefined ? undefined : fontBytes(dict), maxOutput));
};
import { OPEN_SYNC_CLIENT } from '../collaboration/protocol';
import { ProposalPictureMediaTooLargeError, StaleProposalError } from '../proposals';
import { PptxExportError } from '../structuredExport';
import type {
  PptxExportFailure,
  PptxExportOptions,
  PptxExportResult,
  PptxMarkdownContent,
  PptxMarkdownOptions,
  PptxStructuredContent,
} from '../structuredExport';
import type { Proposal, ProposalAcceptance, ProposalDiffSlide, ProposalEdit, ProposalPreview, ProposalStripEntry } from '../proposals';
import { stampCommentSteps } from '../edits';
import type {
  PptxEditRefusal,
  PptxEditRequest,
  PptxEditResult,
  PptxFindRequest,
  PptxFindResult,
  PptxReadRequest,
  PptxReadResult,
  PptxTextField,
  PptxValidationResult,
} from '../edits';
import type {
  CollaborationReplica,
  CollaborationUpdateOrigin,
} from '../collaboration/types';
import type {
  AnimationDraft,
  AnimationPatch,
  AnimationReceipt,
  SlideMotion,
  SlideTransitionPatch,
} from '../types';
import type {
  CommentDraft,
  CommentEditor,
  CommentFlavor,
  CommentReceipt,
  CommentSnapshot,
  PptxReplaceAllReceipt,
  PptxTextQuery,
  PptxTextQueryResult,
  DeckSnapshot,
  HistoryProfile,
  HistoryResult,
  HitTestResult,
  HyperlinkTarget,
  ParagraphAlignment,
  ParagraphPropertiesPatch,
  PictureDraft,
  PresetShapeDraft,
  Profiled,
  ProfiledLayout,
  PptxFontFace,
  PptxCaretAnchor,
  PptxTextMatch,
  PptxTextSearchOptions,
  ShapeAdjustReceipt,
  ShapeDraft,
  ShapeFillReceipt,
  ShapeReceipt,
  ShapeRect,
  ShapeStroke,
  ShapeStrokeReceipt,
  ShapeTransformEntry,
  ShapeTransformReceipt,
  ShapesReceipt,
  ArrangeMode,
  ArrangeRelative,
  LineDraft,
  ShapeZOrderReceipt,
  SlideDisplayList,
  SlideReceipt,
  StorySnapshot,
  TextReceipt,
  TextParagraphDraft,
  TextStyle,
  TextStylePatch,
  TransformReceipt,
  TableReceipt,
  AltTextDraft,
  AltTextReceipt,
  ChartDataReceipt,
  ChartDataSnapshot,
  ChartTable,
  MediaDraft,
  MediaOptionsPatch,
  MediaReceipt,
  MediaSnapshot,
  BuiltinTheme,
  DeckTheme,
  ThemeColorSlot,
  ThemeDefinition,
  ThemeFontSlot,
  ThemeReceipt,
  PictureCropFractions,
  PictureMedia,
  PictureReceipt,
  TableAxis,
  TableBorderDraft,
  TableCellRange,
  TableDraft,
  TableStyleOptions,
  MasterSummary,
  SectionReceipt,
  SectionSnapshot,
  SlideBackground,
  SlideBackgroundReceipt,
  SlideBackgroundSummary,
  SlideSize,
  SlideSizeMode,
  SlideSizeReceipt,
} from '../types';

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

export type PresentationCommandReadResult = Extract<PptxReadResult, { ok: false }> | (
  Extract<PptxReadResult, { ok: true }> & { sources: { storyId: string; paragraphs: {
    paragraphId: string; text: string; fields: PptxTextField[]; editable: boolean;
  }[] }[] }
);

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
  acceptProposal(id: string, options?: { force?: boolean }): ProposalAcceptance;
  rejectProposal(id: string): boolean;
  readonly clientId: number;
  fork(): PresentationHandle;
  /** Joins a shared session: table row and column insert/delete are refused from now on. Call it before the first edit on a handle that joins a shared session. */
  setCollaborative(): void;
  isCollaborative(): boolean;
  layouts(): Array<{ id: string; name: string | null; type: string | null; masterId: string | null; placeholders: Array<{ id: string; name: string; type: string | null; idx: number | null }> }>;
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
  findAllText(query: PptxTextQuery, options?: { limit?: number }): PptxTextQueryResult;
  /**
   * Replaces every occurrence of `query` a replacement can change, as one change and one undo
   * step; an empty `replacement` deletes them. Ignores case unless `query.matchCase` is true.
   * @experimental
   */
  replaceAllText(query: PptxTextQuery, replacement: string): ({ ok: true } & PptxReplaceAllReceipt) | PptxEditRefusal;
  registerFont(face: PptxFontFace): number;
  /** Registers a face drawn only where a run's own face has no glyph. */
  registerFallbackFont(face: PptxFontFace): number;
  /** Gives PNG export the complete bytes of a family layout measured with only part of. */
  replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: { id: number; bold?: boolean; italic?: boolean }) => boolean): void;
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
  insertTextProfiled(
    storyId: string,
    index: number,
    text: string,
    style?: TextStyle
  ): Profiled<TextReceipt>;
  deleteText(storyId: string, start: number, end: number): TextReceipt;
  deleteTextProfiled(storyId: string, start: number, end: number): Profiled<TextReceipt>;
  formatText(storyId: string, start: number, end: number, patch: TextStylePatch): TextReceipt;
  setStoryParagraphs(storyId: string, paragraphs: readonly TextParagraphDraft[]): StorySnapshot;
  insertParagraphBreak(storyId: string, index: number): TextReceipt;
  /** Sets the alignment of every paragraph the range touches; `null` restores
   *  the inherited value. */
  setParagraphAlignment(
    storyId: string,
    start: number,
    end: number,
    alignment: ParagraphAlignment | null
  ): TextReceipt;
  /** Sets list markers, list levels and spacing on every paragraph the range touches. */
  setParagraphProperties(
    storyId: string,
    start: number,
    end: number,
    properties: ParagraphPropertiesPatch
  ): TextReceipt;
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
  insertSlide(
    index: number,
    layoutPartPath?: string,
    options?: { instantiatePlaceholders?: boolean }
  ): SlideReceipt;
  insertSlideProfiled(
    index: number,
    layoutPartPath?: string,
    options?: { instantiatePlaceholders?: boolean }
  ): Profiled<SlideReceipt>;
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
  setShapeStroke(
    slideId: string,
    shapeId: string,
    stroke: ShapeStroke
  ): ShapeStrokeReceipt;
  setShapeAdjust(
    slideId: string,
    shapeId: string,
    adjustments: Record<string, number>
  ): ShapeAdjustReceipt;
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
  replyToComment(
    commentId: string,
    reply: { author: string; initials?: string; text: string; created: string }
  ): CommentReceipt;
  /** Resolves or reopens a modern comment. */
  setCommentStatus(commentId: string, resolved: boolean): CommentReceipt;
  /** Moves a root comment on its slide; coordinates are safe integer EMU. */
  setCommentPosition(commentId: string, position: { xEmu: number; yEmu: number }): CommentReceipt;
  removeComment(commentId: string): CommentReceipt;
  /** Only legal while the deck has no comments. */
  setCommentFlavor(flavor: CommentFlavor): CommentFlavor;
  comments(): CommentSnapshot[];
  /** Legacy comments or modern threads; only modern ones can be resolved. */
  commentFlavor(): CommentFlavor;
  moveShape(slideId: string, shapeId: string, x: number, y: number): TransformReceipt;
  moveShapeProfiled(
    slideId: string,
    shapeId: string,
    x: number,
    y: number
  ): Profiled<TransformReceipt>;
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
  onUpdate(
    listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  ): () => void;
  dispose(): void;
}

let initialized = false;

/** @internal */
export class PresentationPeerError extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
    this.name = 'PresentationPeerError';
  }
}

const replayMethods = [
  'insertText', 'deleteText', 'formatText', 'setStoryParagraphs', 'insertParagraphBreak', 'setParagraphAlignment',
  'setParagraphProperties', 'setTextLink', 'insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn',
  'addTable', 'setTableCellFill', 'setTableCellBorders', 'mergeTableCells', 'splitTableCell', 'distributeTable',
  'setTableStyleOptions', 'setPictureCrop', 'replacePicture', 'resetPicture', 'setShapeAltText', 'setChartData',
  'applyTheme', 'applyBuiltinTheme', 'setThemeColor', 'setThemeFont', 'addMedia', 'setMediaOptions', 'insertSlide', 'duplicateSlide', 'deleteSlide', 'moveSlide', 'setSlideNotes', 'setSlideLayout', 'addTextBox', 'addShape', 'addPicture',
  'setSlideHidden', 'setSlideBackground', 'addSection', 'renameSection', 'removeSection', 'moveSection', 'setSlideSize',
  'materializeMasters', 'setSlideTransition', 'addAnimation', 'setAnimation', 'removeAnimation', 'moveAnimation',
  'removeShape', 'moveShape', 'resizeShape', 'setShapeRect', 'setShapeFill', 'setShapeStroke',
  'setShapeAdjust', 'setShapeTransforms', 'arrangeShapes', 'groupShapes', 'ungroupShapes', 'removeShapes',
  'duplicateShapes', 'addLine', 'bringShapeToFront', 'sendShapeToBack', 'bringShapeForward', 'sendShapeBackward',
  'addComment', 'replyToComment', 'setCommentStatus', 'setCommentPosition', 'removeComment',
  'setCommentFlavor', 'setCommentText', 'replaceAllText', 'propose', 'acceptProposal', 'rejectProposal', 'applyEdits',
  'addUndoBoundary', 'undo', 'redo',
] as const satisfies readonly (keyof PresentationHandle)[];

/** @internal */
export type PresentationReplayOp = {
  [K in typeof replayMethods[number]]: { method: K; args: Parameters<PresentationHandle[K]> }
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
export type PresentationPeerHandle = Pick<PresentationHandle,
  'clientId' | 'snapshot' | 'story' | 'anchorCaret' | 'resolveCaretAnchor' | 'version' |
  'readContent' | 'findText' | 'exportStructured' | 'exportMarkdown' | 'validateEdits' |
  'searchText' | 'isProposalsAvailable' | 'listProposals' | 'previewProposal' |
  'layoutProposalSlide' | 'layoutProposalDiffSlide' | 'layoutProposalDiffSlideById' | 'proposalSlideStrip' | 'layoutSlide' | 'renderPng' | 'hitTest' |
  'mediaBytes' | 'metafileSvg' | 'save' | 'canUndo' | 'canRedo' | 'undoCaptureMode' | 'onUpdate' | 'dispose'
>;

type PeerMode = { kind: 'baseline' } | { kind: 'peer'; identity: string };
type PeerInternals = {
  registerFonts(): Promise<void>;
  adopt(): void;
  hydration(): string;
  metadata(): PresentationMetadata;
  displayListJson(slideIndex: number): string;
  replay(envelope: PresentationReplayEnvelope, captured?: (reply: PresentationReplayReply) => void): PresentationReplayReply;
};
const peerInternals = new WeakMap<PresentationPeerHandle, PeerInternals>();

function peerInternal(handle: PresentationPeerHandle): PeerInternals {
  const internal = peerInternals.get(handle);
  if (!internal) throw new PresentationPeerError('stage', 'Presentation is not a retained replay handle');
  return internal;
}

/** @internal */
export function openPresentationReplayBaseline(
  bytes: Uint8Array, options: OpenPresentationOptions = {}
): PresentationPeerHandle {
  try {
    return openPresentationInternal(bytes, options, { kind: 'baseline' });
  } catch (error) {
    throw peerError(error);
  }
}

/** @internal */
export function openPresentationPeerDeck(
  bytes: Uint8Array, identity: string, options: Omit<OpenPresentationOptions, 'clientId'> = {}
): PresentationPeerHandle {
  try {
    return openPresentationInternal(bytes, options, { kind: 'peer', identity });
  } catch (error) {
    throw peerError(error);
  }
}

/** @internal */
export function registerPresentationPeerFonts(handle: PresentationPeerHandle): Promise<void> {
  return peerInternal(handle).registerFonts();
}

/** @internal */
export function adoptPresentationPeerIdentity(handle: PresentationPeerHandle): void {
  peerInternal(handle).adopt();
}

/** @internal */
export function presentationPeerHydration(handle: PresentationPeerHandle): string {
  return peerInternal(handle).hydration();
}

/** @internal */
export function presentationPeerMetadata(handle: PresentationPeerHandle): PresentationMetadata {
  return peerInternal(handle).metadata();
}

/** @internal */
export function presentationPeerDisplayListJson(handle: PresentationPeerHandle, slideIndex: number): string {
  return peerInternal(handle).displayListJson(slideIndex);
}

/** @internal */
export function replayPresentation(
  handle: PresentationPeerHandle, envelope: PresentationReplayEnvelope,
  captured?: (reply: PresentationReplayReply) => void
): PresentationReplayReply {
  return peerInternal(handle).replay(envelope, captured);
}

type SessionMetadataDocument = PptxDocument & { sessionMetadataJson(): string };
type PresentationMetadata = {
  slides: { id: string; index: number; name: string | null; layoutPartPath: string | null;
    hidden?: boolean; sectionId?: string; background?: SlideBackgroundSummary }[];
  layouts?: {
    partPath: string;
    name: string | null;
    layoutType: string | null;
    masterPartPath?: string | null;
  }[];
  size: { width: number; height: number };
  sizeType?: string;
  sections?: SectionSnapshot[];
  masters?: MasterSummary[];
  /** `slides` lists the masters and layouts. */
  masterView?: boolean;
};
type PptxStoryFormattingTarget = { slideId: string; shapeId: string; storyId: string };
type StoryFormattingDocument = PptxDocument & { storyFormattingJson(args: string): string };

export function presentationStoryFormatting(handle: PresentationHandle, target: PptxStoryFormattingTarget): StorySnapshot {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation story formatting is unavailable');
  return context.jsonWasmCall(() => (context.doc as StoryFormattingDocument).storyFormattingJson(JSON.stringify({
    slideId: target.slideId, shapeId: target.shapeId, storyId: target.storyId,
  })));
}

export function presentationDeleteTextJoiningParagraphs(
  handle: PresentationHandle, storyId: string, start: number, end: number
): TextReceipt {
  const context = presentationContexts.get(handle);
  if (!context || context.peer) throw new Error('Presentation paragraph joining is unavailable');
  return context.jsonWasmCall(() => context.doc.deleteTextJson(JSON.stringify({
    storyId, start, end, allowParagraphJoin: true,
  })), true);
}

const metadataSymbol = Symbol.for('@betteroffice/pptx/presentation-metadata');

export function presentationMetadata(handle: PresentationHandle): PresentationMetadata {
  const context = presentationContexts.get(handle);
  if (context) {
    return context.jsonWasmCall(() => (context.doc as SessionMetadataDocument).sessionMetadataJson());
  }
  const read = (handle as unknown as Record<symbol, (() => PresentationMetadata) | undefined>)[metadataSymbol];
  if (read) return read();
  throw new Error('Presentation metadata is unavailable');
}

/** @experimental */
export function presentationDisplayListJson(handle: PresentationHandle, slideIndex: number): string {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation display list is unavailable');
  return context.wasmCall(() => context.renderer.layoutSlideJson(context.doc, slideIndex));
}

/** @internal Renders one tentative shape rectangle without changing the presentation. */
export function presentationShapeRectPreview(
  handle: PresentationHandle, slideId: string, shapeId: string, rect: ShapeRect,
): SlideDisplayList {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation shape preview is unavailable');
  return context.jsonWasmCall(() => context.renderer.previewShapeRectJson(
    context.doc, { slideId, shapeId, ...rect },
  ));
}

export function isProposalsAvailable(): boolean {
  return typeof PptxDocument.prototype.proposeJson === 'function'
    && typeof PptxRenderer.prototype.layoutProposalSlideJson === 'function';
}
let initialization: Promise<void> | undefined;

export function initWasm(
  input?: WasmInitInput
): Promise<void> {
  if (initialized) return Promise.resolve();
  if (initialization) return initialization;
  let asset: URL | undefined;
  initialization = initWasmModule({ module_or_path: input ?? packagedWasmInput(asset = wasmAssetUrl()) }).then(
    () => {
      initialized = true;
    },
    (error: unknown) => {
      initialization = undefined;
      throw asset && engineKind !== 'native' ? packagedWasmError(asset, error) : toError(error);
    }
  );
  return initialization;
}

export function isWasmAvailable(): boolean {
  return typeof WebAssembly === 'object';
}

export function wasmVersion(): string {
  requireInitialized();
  return rendererVersion();
}

export function inspectPresentation(
  bytes: Uint8Array,
  options: InspectPresentationOptions = {}
): unknown {
  requireInitialized();
  return call(() => options.includeMedia === false
    ? parsePptxJsonWithoutMedia(bytes)
    : parsePptxJson(bytes));
}

type ExportOutcome<T> = { ok: true; content: T } | { ok: false; failure: PptxExportFailure };

function exported<T>(operation: () => string): T {
  const outcome = jsonCall<ExportOutcome<T>>(operation);
  if (!outcome.ok) throw new PptxExportError(outcome.failure);
  return outcome.content;
}

/**
 * Exports PPTX bytes as structured content whose anchors address the returned snapshot. No
 * session, DOM or font is involved. Throws `PptxExportError` for refused options and an `Error`
 * for bytes that are not a readable PPTX.
 */
export async function exportPptxStructured(
  bytes: Uint8Array,
  options: PptxExportOptions = {}
): Promise<PptxStructuredContent> {
  await initWasm();
  const json = requestJson(options);
  return exported(() => exportPptxStructuredJson(bytes, json));
}

/** `exportPptxStructured` rendered as Markdown with anchor markers. */
export async function exportPptxMarkdown(
  bytes: Uint8Array,
  options: PptxExportOptions = {}
): Promise<PptxMarkdownContent> {
  await initWasm();
  const json = requestJson(options);
  return exported(() => exportPptxMarkdownJson(bytes, json));
}

/**
 * Renders structured content (schema version 1) as Markdown. Content the renderer cannot trust
 * refuses with `invalid-content`.
 */
export async function renderPptxMarkdown(
  content: PptxStructuredContent,
  options: PptxMarkdownOptions = {}
): Promise<PptxMarkdownContent> {
  await initWasm();
  const json = requestJson(options);
  return exported(() => renderPptxMarkdownJson(JSON.stringify(content), json));
}

export function decodeTiffImage(bytes: Uint8Array): Uint8Array {
  requireInitialized();
  return construct(() => decodeTiffPng(bytes));
}

export function openPresentation(
  bytes: Uint8Array,
  options: OpenPresentationOptions = {}
): PresentationHandle {
  return openPresentationInternal(bytes, options);
}

function openPresentationInternal(
  bytes: Uint8Array, options: OpenPresentationOptions, peer?: PeerMode
): PresentationHandle {
  requireInitialized();
  if (options.clientId !== undefined && options.clientId >= OPEN_SYNC_CLIENT) {
    const message = 'client id must be a positive safe integer below Number.MAX_SAFE_INTEGER - 1';
    throw peer ? new PresentationPeerError('clientId', message) : new Error(message);
  }
  const faces = peer ? [
    ...(options.fonts ?? []).map((face) => ({ ...face, bytes: new Uint8Array(face.bytes), fallback: false })),
    ...(options.fallbackFonts ?? []).map((face) => ({ ...face, bytes: new Uint8Array(face.bytes), fallback: true })),
  ] : [];
  const peerUpdate = peer && options.initialUpdate !== undefined
    ? options.initialUpdate : undefined;
  const collaborationClientId = peer ? options.clientId : options.clientId ?? clientId();
  const doc = construct(() => peer
    ? peer.kind === 'baseline'
      ? PptxDocument.openReplayBaseline(bytes, collaborationClientId, peerUpdate)
      : PptxDocument.openPeerDeckJson(bytes, peer.identity, peerUpdate)
    : options.initialUpdate === undefined
      ? PptxDocument.openCollaborative(bytes, collaborationClientId!)
      : PptxDocument.openCollaborativeFromUpdate(
          options.initialUpdate,
          collaborationClientId!,
          bytes
        )
  );
  let renderer: PptxRenderer;
  try {
    renderer = construct(() => new PptxRenderer());
  } catch (error) {
    try { doc.free(); } catch {}
    throw peer ? peerError(error) : error;
  }
  const exportFaces = new Map<number, PngFontFace & { id: number; fallback?: boolean }>();
  const keepFace = (id: number, font: PngFontFace, fallback = false) => {
    const { family, bold = false, italic = false, bytes, face } = font;
    exportFaces.set(id, { id, family, bold, italic, bytes: bytes.slice(), fallback, ...(face && { face }) });
    return id;
  };
  if (!peer) {
    try {
      for (const face of options.fonts ?? []) keepFace(registerFont(renderer, face), face);
      for (const face of options.fallbackFonts ?? []) keepFace(registerFont(renderer, face, true), face, true);
    } catch (error) {
      try { renderer.free(); } catch {}
      try { doc.free(); } catch {}
      throw error;
    }
  }
  const listeners = new Map<
    number,
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();
  const pendingUpdates: Array<{
    update: Uint8Array;
    origin: CollaborationUpdateOrigin;
  }> = [];
  let nextListenerId = 0;
  let disposed = false;
  let observerInstalled = false;
  let wasmCallDepth = 0;
  let flushingUpdates = false;

  const assertAlive = (): void => {
    if (disposed) throw new Error('presentation handle is disposed');
  };

  const flushUpdates = (): void => {
    if (disposed || flushingUpdates || wasmCallDepth !== 0) return;
    flushingUpdates = true;
    try {
      while (!disposed && pendingUpdates.length > 0) {
        const event = pendingUpdates.shift();
        if (!event) break;
        for (const [id, listener] of [...listeners]) {
          if (disposed) return;
          if (listeners.get(id) !== listener) continue;
          try {
            listener(event.update.slice(), event.origin);
          } catch {}
        }
      }
    } finally {
      flushingUpdates = false;
      if (disposed) pendingUpdates.length = 0;
    }
  };

  const drainWasmUpdates = (): void => {
    if (!observerInstalled || disposed) return;
    while (true) {
      const encoded = doc.drainUpdateEvent();
      if (encoded.byteLength === 0) return;
      const origin = encoded[0];
      if (origin !== 0 && origin !== 1) {
        throw new Error(`pptx wasm returned unknown update origin ${origin}`);
      }
      pendingUpdates.push({
        update: encoded.subarray(1),
        origin: origin === 0 ? 'local' : 'remote',
      });
    }
  };

  const wasmCall = <T,>(operation: () => T, drainUpdates = false): T => {
    assertAlive();
    wasmCallDepth += 1;
    try {
      let result: T | undefined;
      let failure: unknown;
      let failed = false;
      try {
        result = operation();
      } catch (error) {
        failure = error;
        failed = true;
      }
      if (drainUpdates) {
        try {
          drainWasmUpdates();
        } catch (error) {
          if (!failed) {
            failure = error;
            failed = true;
          }
        }
      }
      if (failed) throw toError(failure);
      return result as T;
    } finally {
      wasmCallDepth -= 1;
      if (wasmCallDepth === 0) flushUpdates();
    }
  };

  const jsonWasmCall = <T,>(operation: () => string, drainUpdates = false): T =>
    wasmCall(() => JSON.parse(operation()) as T, drainUpdates);

  const selectedSlides = (slideIds: readonly string[]): { order: string[]; selected: string[] } => {
    const order = presentationMetadata(handle).slides.map((slide) => slide.id);
    if (!Array.isArray(slideIds) || slideIds.length === 0) throw new TypeError('Slide ids must be a non-empty array');
    const wanted = new Set(slideIds);
    if (wanted.size !== slideIds.length) throw new RangeError('Slide ids must be distinct');
    const live = new Set(order);
    const missing = slideIds.find((id) => !live.has(id));
    if (missing !== undefined) throw new RangeError(`Unknown slide ${missing}`);
    return { order, selected: order.filter((id) => wanted.has(id)) };
  };

  const slideGroup = <T,>(operation: () => T): T => wasmCall(() => {
    if (handle.undoCaptureMode() !== 'auto') return operation();
    handle.addUndoBoundary();
    handle.setUndoCaptureMode('manual');
    try {
      return operation();
    } finally {
      handle.setUndoCaptureMode('auto');
      handle.addUndoBoundary();
    }
  });

  const proposalMedia = (diff: ProposalDiffSlide): ProposalDiffSlide => {
    const media: NonNullable<ProposalDiffSlide['media']> = [];
    for (const assetId of frameAssetIds(diff.frame)) {
      if (assetId.startsWith('pending-media:')) continue;
      try {
        let source = wasmCall(() => doc.mediaBytes(assetId));
        if (isTiff(source) && source.byteLength <= MAX_TIFF_BYTES) source = decodeTiffImage(source);
        const bytes = metafileImageBytes(source, () => wasmCall(() => doc.metafileSvg(assetId)));
        if (!bytes.byteLength) continue;
        media.push({ assetId, bytes: new Uint8Array(bytes).buffer });
      } catch {}
    }
    return { ...diff, media };
  };

  const ensureUpdateObserver = (): void => {
    if (observerInstalled) return;
    wasmCall(() => doc.startUpdateObservation());
    observerInstalled = true;
  };

  const clearUnusedUpdateObserver = (): void => {
    if (!observerInstalled || listeners.size > 0 || disposed) return;
    pendingUpdates.length = 0;
    wasmCall(() => doc.clearUpdateObservation());
    observerInstalled = false;
  };

  const sourceBytes = peer || options.retainSource === false ? undefined : new Uint8Array(bytes);
  let collaborative = false;
  const handle: PresentationHandle = {
    fork() {
      assertAlive();
      if (!sourceBytes) throw new Error('Presentation source is unavailable for fork');
      const forked = openPresentation(sourceBytes, { initialUpdate: handle.encodeStateAsUpdate() });
      if (collaborative) forked.setCollaborative();
      return forked;
    },
    setCollaborative() {
      collaborative = true;
      wasmCall(() => doc.setCollaborative());
    },
    isCollaborative() {
      return collaborative;
    },
    layouts() {
      assertAlive();
      if (!sourceBytes) throw new Error('Presentation source is unavailable for layouts');
      type LayoutShape = { id: number; name: string; placeholder?: { placeholderType: string | null; index: number | null } | null; children?: LayoutShape[] };
      const placeholders = (shapes: LayoutShape[]): ReturnType<PresentationHandle['layouts']>[number]['placeholders'] => shapes.flatMap(shape => [
        ...(shape.placeholder ? [{ id: String(shape.id), name: shape.name, type: shape.placeholder.placeholderType, idx: shape.placeholder.index }] : []),
        ...placeholders(shape.children ?? []),
      ]);
      const parsed = inspectPresentation(sourceBytes, { includeMedia: false }) as {
        layouts: Array<{ partPath: string; name: string | null; layoutType: string | null; masterPartPath: string | null; shapes: LayoutShape[] }>;
        masters: Array<{ partPath: string; layoutPartPaths: string[] }>;
      };
      return parsed.layouts.map(layout => ({ id: layout.partPath, name: layout.name, type: layout.layoutType, masterId: layout.masterPartPath ?? parsed.masters.find(master => master.layoutPartPaths.includes(layout.partPath))?.partPath ?? null, placeholders: placeholders(layout.shapes) }));
    },
    isProposalsAvailable,
    propose(agentId, note, edits) {
      return jsonWasmCall(() => doc.proposeJson(JSON.stringify({ agentId, note, edits })));
    },
    listProposals() {
      return isProposalsAvailable() ? jsonWasmCall(() => doc.listProposalsJson()) : [];
    },
    previewProposal(id) {
      return jsonWasmCall(() => doc.previewProposalJson(JSON.stringify({ id })));
    },
    proposalSlideStrip(id) {
      if (!isProposalsAvailable() || typeof doc.proposalSlideStripJson !== 'function') return [];
      return jsonWasmCall(() => doc.proposalSlideStripJson(id));
    },
    layoutProposalDiffSlideById(id, slideId) {
      if (!isProposalsAvailable() || typeof renderer.layoutProposalDiffSlideByIdJson !== 'function') {
        throw new Error('Proposal slide previews are unavailable');
      }
      return proposalMedia(jsonWasmCall<ProposalDiffSlide>(() => renderer.layoutProposalDiffSlideByIdJson(doc, id, slideId)));
    },
    layoutProposalDiffSlide(id, slideIndex) {
      return proposalMedia(jsonWasmCall<ProposalDiffSlide>(() => renderer.layoutProposalDiffSlideJson(doc, id, slideIndex)));
    },
    layoutProposalSlide(id, slideIndex) {
      return jsonWasmCall(() => renderer.layoutProposalSlideJson(doc, id, slideIndex));
    },
    acceptProposal(id, options) {
      return jsonWasmCall(() => doc.acceptProposalJson(JSON.stringify({ id, force: options?.force ?? false })), true);
    },
    rejectProposal(id) {
      return jsonWasmCall(() => doc.rejectProposalJson(JSON.stringify({ id })));
    },
    get clientId(): number {
      return wasmCall(() => doc.clientId);
    },
    snapshot(): DeckSnapshot {
      return jsonWasmCall(() => doc.snapshotJson());
    },
    story(storyId: string): StorySnapshot {
      return jsonWasmCall(() => doc.storyJson(JSON.stringify({ storyId })));
    },
    anchorCaret(storyId, index): PptxCaretAnchor {
      return jsonWasmCall(() => doc.anchorCaretJson(JSON.stringify({ storyId, index })));
    },
    resolveCaretAnchor(anchor): number | null {
      return jsonWasmCall(() =>
        doc.resolveCaretAnchorJson(
          JSON.stringify({ storyId: anchor.storyId, position: anchor.position })
        )
      );
    },
    version(): string {
      return wasmCall(() => doc.documentVersion());
    },
    readContent(request = {}) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.readContentJson(json));
    },
    readCommandContent(request = {}) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.readCommandContentJson(json));
    },
    historyStep(direction) {
      return jsonWasmCall(() => direction === 'undo' ? doc.undoReceiptJson() : doc.redoReceiptJson(), true);
    },
    findText(request) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.findTextJson(json));
    },
    exportStructured(options = {}) {
      const json = requestJson(options);
      return jsonWasmCall(() => doc.exportStructuredJson(json));
    },
    exportMarkdown(options = {}) {
      const json = requestJson(options);
      return jsonWasmCall(() => doc.exportMarkdownJson(json));
    },
    validateEdits(request) {
      const json = requestJson(request);
      return jsonWasmCall(() => doc.validateEditsJson(json));
    },
    applyEdits(request) {
      const json = requestJson(stampCommentSteps(request));
      return jsonWasmCall(() => doc.applyEditsJson(json), true);
    },
    findAllText(query, options = {}) {
      const limit = options.limit;
      if (limit !== undefined && (!Number.isSafeInteger(limit) || limit < 0)) {
        throw new RangeError('search limit must be a non-negative safe integer');
      }
      return jsonWasmCall(() => doc.findAllTextJson(requestJson({
        query, ...(limit === undefined ? {} : { limit: Math.min(limit, 0xffffffff) }),
      })));
    },
    replaceAllText(query, replacement) {
      return jsonWasmCall(() => doc.replaceAllTextJson(requestJson({ query, replacement })), true);
    },
    searchText(query, options = {}) {
      if (!query) return [];
      const limit = options.limit ?? Number.POSITIVE_INFINITY;
      if ((!Number.isSafeInteger(limit) && limit !== Number.POSITIVE_INFINITY) || limit < 0) {
        throw new RangeError('search limit must be a non-negative safe integer');
      }
      return jsonWasmCall(() =>
        doc.searchTextJson(JSON.stringify({
          query,
          caseSensitive: options.caseSensitive ?? false,
          limit: Number.isFinite(limit) ? Math.min(limit, 0xffffffff) : undefined,
        }))
      );
    },
    registerFont(face: PptxFontFace): number {
      return keepFace(wasmCall(() => registerFont(renderer, face)), face);
    },
    registerFallbackFont(face: PptxFontFace): number {
      return keepFace(wasmCall(() => registerFont(renderer, face, true)), face, true);
    },
    replaceExportFace(family: string, bytes: Uint8Array, keep?: (face: { id: number; bold?: boolean; italic?: boolean }) => boolean): void {
      upgradeExportFaces(exportFaces.values(), family, bytes, keep);
      releasePng(doc);
    },
    renderPng(target: PptxPngTarget, options: PptxPngOptions = {}): Promise<Uint8Array> {
      let slide: number;
      let slideId: string;
      try {
        assertAlive();
        if (typeof target !== 'object' || target === null || Object.keys(target).length !== 1 || !('slide' in target)) {
          throw new TypeError('target must be { slide } with a slide index or ID');
        }
        const slides = jsonWasmCall<DeckSnapshot>(() => doc.snapshotJson()).slides;
        const key = target.slide;
        if (typeof key === 'string') {
          slide = slides.findIndex((candidate) => candidate.id === key);
          if (slide < 0) throw new RangeError(`no slide with ID ${JSON.stringify(key)}`);
        } else if (typeof key === 'number' && Number.isInteger(key)) {
          if (key < 0 || key >= slides.length) throw new RangeError(`slide index ${key} out of range for ${slides.length} slide(s)`);
          slide = key;
        } else throw new TypeError('slide must be an ID (string) or an index (number)');
        slideId = slides[slide]!.id;
      } catch (error) {
        return Promise.reject(error);
      }
      return renderEnginePng({
        doc, renderer,
        displayList: (index) => jsonWasmCall<SlideDisplayList>(() => renderer.exportSlideJson(doc, index)),
        media: (assetId) => {
          assertAlive();
          let source: Uint8Array;
          try {
            source = wasmCall(() => doc.mediaBytes(assetId));
            if (isTiff(source) && source.byteLength <= MAX_TIFF_BYTES) source = decodeTiffImage(source);
          } catch { return undefined; }
          return exportPictureBytes(source, () => {
            try { return wasmCall(() => doc.metafileSvg(assetId)); } catch { return undefined; }
          });
        },
        fonts: () => [...exportFaces.values()],
      }, { slide, id: slideId }, options).then((bytes) => { assertAlive(); return bytes; }, (error) => { assertAlive(); throw error; });
    },
    layoutSlide(slideIndex: number): SlideDisplayList {
      return jsonWasmCall(() => renderer.layoutSlideJson(doc, slideIndex));
    },
    layoutSlideProfiled(slideIndex: number): ProfiledLayout {
      return jsonWasmCall(() => renderer.layoutSlideProfiledJson(doc, slideIndex));
    },
    hitTest(x: number, y: number): HitTestResult | null {
      return jsonWasmCall(() => renderer.hitTestJson(x, y));
    },
    mediaBytes(partPath: string): Uint8Array {
      return wasmCall(() => doc.mediaBytes(partPath));
    },
    metafileSvg(partPath: string): Uint8Array | undefined {
      return wasmCall(() => doc.metafileSvg(partPath));
    },
    save(options?: SavePresentationOptions): Uint8Array {
      if (!options) return wasmCall(() => renderer.saveBytes(doc));
      const saver = construct(() => new PptxRenderer());
      try {
        for (const face of options.fonts) wasmCall(() => registerFont(saver, face));
        for (const face of options.fallbackFonts ?? []) wasmCall(() => registerFont(saver, face, true));
        return wasmCall(() => saver.saveBytes(doc));
      } finally {
        saver.free();
      }
    },
    insertText(storyId, index, text, style = {}): TextReceipt {
      return jsonWasmCall(
        () => doc.insertTextJson(JSON.stringify({ storyId, index, text, style })),
        true
      );
    },
    insertTextProfiled(storyId, index, text, style = {}): Profiled<TextReceipt> {
      return jsonWasmCall(
        () => doc.insertTextProfiledJson(JSON.stringify({ storyId, index, text, style })),
        true
      );
    },
    deleteText(storyId, start, end): TextReceipt {
      return jsonWasmCall(
        () => doc.deleteTextJson(JSON.stringify({ storyId, start, end })),
        true
      );
    },
    deleteTextProfiled(storyId, start, end): Profiled<TextReceipt> {
      return jsonWasmCall(
        () => doc.deleteTextProfiledJson(JSON.stringify({ storyId, start, end })),
        true
      );
    },
    formatText(storyId, start, end, patch): TextReceipt {
      return jsonWasmCall(
        () => doc.formatTextJson(JSON.stringify({ storyId, start, end, patch })),
        true
      );
    },
    insertParagraphBreak(storyId, index): TextReceipt {
      return jsonWasmCall(
        () => doc.insertParagraphBreakJson(JSON.stringify({ storyId, index })),
        true
      );
    },
    setParagraphAlignment(storyId, start, end, alignment): TextReceipt {
      return jsonWasmCall(
        () =>
          doc.setParagraphAlignmentJson(JSON.stringify({ storyId, start, end, alignment })),
        true
      );
    },
    setParagraphProperties(storyId, start, end, properties): TextReceipt {
      return jsonWasmCall(
        () => doc.setParagraphPropertiesJson(JSON.stringify({ storyId, start, end, properties })),
        true
      );
    },
    setTextLink(storyId, start, end, link): TextReceipt {
      return jsonWasmCall(
        () => doc.setTextLinkJson(JSON.stringify({ storyId, start, end, link })),
        true
      );
    },
    insertTableRow(slideId, shapeId, index, position, cells): TableReceipt {
      return jsonWasmCall(() => doc.insertTableRowJson(JSON.stringify({ slideId, shapeId, index, position, cells })), true);
    },
    checkTableEdit(method, slideId, shapeId, index, position, cells, width): void {
      const edit = { insertTableRow: 'insertRow', deleteTableRow: 'deleteRow', insertTableColumn: 'insertColumn', deleteTableColumn: 'deleteColumn' }[method];
      wasmCall(() => doc.checkTableEditJson(JSON.stringify({ edit, slideId, shapeId, index, position, cells, width })));
    },
    deleteTableRow(slideId, shapeId, index): TableReceipt {
      return jsonWasmCall(() => doc.deleteTableRowJson(JSON.stringify({ slideId, shapeId, index })), true);
    },
    insertTableColumn(slideId, shapeId, index, position, cells, width): TableReceipt {
      return jsonWasmCall(() => doc.insertTableColumnJson(JSON.stringify({ slideId, shapeId, index, position, cells, width })), true);
    },
    deleteTableColumn(slideId, shapeId, index): TableReceipt {
      return jsonWasmCall(() => doc.deleteTableColumnJson(JSON.stringify({ slideId, shapeId, index })), true);
    },
    addTable(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addTableJson(JSON.stringify({ slideId, draft })), true);
    },
    setTableCellFill(slideId, shapeId, range, color): TableReceipt {
      return jsonWasmCall(() => doc.setTableCellFillJson(JSON.stringify({ slideId, shapeId, range, color })), true);
    },
    setTableCellBorders(slideId, shapeId, range, border): TableReceipt {
      return jsonWasmCall(() => doc.setTableCellBordersJson(JSON.stringify({ slideId, shapeId, range, border })), true);
    },
    mergeTableCells(slideId, shapeId, range): TableReceipt {
      return jsonWasmCall(() => doc.mergeTableCellsJson(JSON.stringify({ slideId, shapeId, range })), true);
    },
    splitTableCell(slideId, shapeId, row, column): TableReceipt {
      return jsonWasmCall(() => doc.splitTableCellJson(JSON.stringify({ slideId, shapeId, row, column })), true);
    },
    distributeTable(slideId, shapeId, axis, range): TableReceipt {
      return jsonWasmCall(() => doc.distributeTableJson(JSON.stringify({ slideId, shapeId, axis, ...(range ? { range } : {}) })), true);
    },
    setTableStyleOptions(slideId, shapeId, options): TableReceipt {
      return jsonWasmCall(() => doc.setTableStyleOptionsJson(JSON.stringify({ slideId, shapeId, options })), true);
    },
    setPictureCrop(slideId, shapeId, crop): PictureReceipt {
      return jsonWasmCall(() => doc.setPictureCropJson(JSON.stringify({ slideId, shapeId, crop })), true);
    },
    replacePicture(slideId, shapeId, media): PictureReceipt {
      return jsonWasmCall(() => doc.replacePictureJson(JSON.stringify({ slideId, shapeId, media })), true);
    },
    resetPicture(slideId, shapeId, size): PictureReceipt {
      return jsonWasmCall(() => doc.resetPictureJson(JSON.stringify({ slideId, shapeId, size: size ?? false })), true);
    },
    setShapeAltText(slideId, shapeId, altText): AltTextReceipt {
      return jsonWasmCall(() => doc.setShapeAltTextJson(JSON.stringify({ slideId, shapeId, altText })), true);
    },
    addMedia(slideId, draft): MediaReceipt {
      return jsonWasmCall(() => doc.addMediaJson(JSON.stringify({ slideId, media: draft })), true);
    },
    setMediaOptions(slideId, shapeId, options): MediaReceipt {
      return jsonWasmCall(() => doc.setMediaOptionsJson(JSON.stringify({ slideId, shapeId, options })), true);
    },
    shapeMedia(slideId, shapeId): MediaSnapshot {
      return jsonWasmCall(() => doc.shapeMediaJson(JSON.stringify({ slideId, shapeId })));
    },
    mediaFile(asset): Uint8Array {
      return wasmCall(() => doc.mediaFileBytes(JSON.stringify({ asset })));
    },
    theme(): DeckTheme {
      return jsonWasmCall(() => doc.themeJson());
    },
    builtinThemes(): BuiltinTheme[] {
      return jsonWasmCall(() => doc.builtinThemesJson());
    },
    themeFromFile(bytes): ThemeDefinition {
      return jsonWasmCall(() => doc.themeFromFileJson(bytes));
    },
    applyTheme(theme): ThemeReceipt {
      return jsonWasmCall(() => doc.applyThemeJson(JSON.stringify({ theme })), true);
    },
    applyBuiltinTheme(id): ThemeReceipt {
      return jsonWasmCall(() => doc.applyBuiltinThemeJson(JSON.stringify({ id })), true);
    },
    setThemeColor(slot, color): ThemeReceipt {
      return jsonWasmCall(() => doc.setThemeColorJson(JSON.stringify({ slot, color })), true);
    },
    setThemeFont(slot, typeface): ThemeReceipt {
      return jsonWasmCall(() => doc.setThemeFontJson(JSON.stringify({ slot, typeface })), true);
    },
    chartData(slideId, shapeId): ChartDataSnapshot {
      return jsonWasmCall(() => doc.chartDataJson(JSON.stringify({ slideId, shapeId })));
    },
    setChartData(slideId, shapeId, table): ChartDataReceipt {
      return jsonWasmCall(() => doc.setChartDataJson(JSON.stringify({ slideId, shapeId, table })), true);
    },
    insertSlide(index, layoutPartPath, options): SlideReceipt {
      return jsonWasmCall(
        () =>
          doc.insertSlideJson(
            JSON.stringify({
              index,
              layoutPartPath: layoutPartPath ?? null,
              ...(options?.instantiatePlaceholders ? { instantiatePlaceholders: true } : {}),
            })
          ),
        true
      );
    },
    setStoryParagraphs(storyId, paragraphs): StorySnapshot {
      return jsonWasmCall(() => doc.setStoryParagraphsJson(JSON.stringify({ storyId, paragraphs })), true);
    },
    duplicateSlide(slideId, toIndex): SlideReceipt {
      return jsonWasmCall(() => doc.duplicateSlideJson(JSON.stringify({ slideId, toIndex })), true);
    },
    insertSlideProfiled(index, layoutPartPath, options): Profiled<SlideReceipt> {
      return jsonWasmCall(
        () =>
          doc.insertSlideProfiledJson(
            JSON.stringify({
              index,
              layoutPartPath: layoutPartPath ?? null,
              ...(options?.instantiatePlaceholders ? { instantiatePlaceholders: true } : {}),
            })
          ),
        true
      );
    },
    deleteSlide(slideId): SlideReceipt {
      return jsonWasmCall(() => doc.deleteSlideJson(JSON.stringify({ slideId })), true);
    },
    moveSlide(slideId, toIndex, sectionId): SlideReceipt {
      return jsonWasmCall(
        () => doc.moveSlideJson(JSON.stringify({ slideId, toIndex, ...(sectionId === undefined ? {} : { sectionId }) })),
        true
      );
    },
    moveSlides(slideIds, toIndex, sectionId): SlideReceipt[] {
      const { order, selected } = selectedSlides(slideIds);
      const moving = new Set(selected);
      const rest = order.filter((id) => !moving.has(id));
      if (!Number.isSafeInteger(toIndex) || toIndex < 0 || toIndex > rest.length) {
        throw new RangeError(`Slide index ${toIndex} is out of range`);
      }
      const sections = sectionId === undefined ? [] : presentationMetadata(handle).sections ?? [];
      const at = sections.findIndex((section) => section.id === sectionId);
      if (sectionId !== undefined && at < 0) throw new RangeError(`Unknown section ${sectionId}`);
      const staying = (ids: readonly string[]) => ids.filter((id) => !moving.has(id));
      const start = sections.slice(0, Math.max(at, 0)).reduce((sum, section) => sum + staying(section.slideIds).length, 0);
      const members = at < 0 ? [] : staying(sections[at]!.slideIds);
      if (sectionId !== undefined && (toIndex < start || toIndex > start + members.length)) {
        throw new RangeError(`Slide index ${toIndex} is outside section ${sectionId}`);
      }
      return slideGroup(() => {
        const current = [...order];
        return selected.flatMap((id, offset) => {
          const previous = offset > 0 ? selected[offset - 1] : rest[toIndex - 1];
          const from = current.indexOf(id);
          current.splice(from, 1);
          const opens = offset === 0 && sectionId !== undefined && toIndex === start;
          const to = opens
            ? members.length ? current.indexOf(members[0]!) : sections.slice(0, at)
              .reduce((sum, section) => sum + section.slideIds.filter((slide) => slide !== id).length, 0)
            : previous === undefined ? 0 : current.indexOf(previous) + 1;
          current.splice(to, 0, id);
          if (offset === 0 && sectionId !== undefined) return [handle.moveSlide(id, to, sectionId)];
          return to === from ? [] : [handle.moveSlide(id, to)];
        });
      });
    },
    duplicateSlides(slideIds): SlideReceipt[] {
      const { order, selected } = selectedSlides(slideIds);
      const after = order.indexOf(selected[selected.length - 1]!) + 1;
      return slideGroup(() => selected.map((id, offset) => handle.duplicateSlide(id, after + offset)));
    },
    deleteSlides(slideIds): SlideReceipt[] {
      const { order, selected } = selectedSlides(slideIds);
      if (selected.length === order.length) throw new RangeError('Deleting every slide would leave the presentation empty');
      return slideGroup(() => selected.map((id) => handle.deleteSlide(id)));
    },
    setSlideLayout(slideId, layoutId, mapping = []): void {
      const targets = mapping.map(([shape, target]) => {
        if (!/^\d+$/u.test(target) || !Number.isSafeInteger(Number(target)) || Number(target) > 0xffffffff) throw new Error('Invalid layout placeholder ID');
        return [shape, Number(target)];
      });
      jsonWasmCall(() => doc.setSlideLayoutJson(JSON.stringify({ slideId, layoutPartPath: layoutId, mapping: targets })), true);
    },
    setSlideNotes(slideId, text): void {
      jsonWasmCall(() => doc.setSlideNotesJson(JSON.stringify({ slideId, text })), true);
    },
    setSlidesLayout(slideIds, layoutPartPath): void {
      const { selected } = selectedSlides(slideIds);
      const mappings = selected.map((slideId) => jsonWasmCall<Array<[string, number]>>(() =>
        doc.slideLayoutMappingJson(JSON.stringify({ slideId, layoutPartPath }))));
      slideGroup(() => {
        selected.forEach((id, index) => handle.setSlideLayout(id, layoutPartPath,
          mappings[index]!.map(([shape, target]) => [shape, String(target)])));
      });
    },
    setSlideHidden(slideId, hidden): boolean {
      return jsonWasmCall(() => doc.setSlideHiddenJson(JSON.stringify({ slideId, hidden })), true);
    },
    setSlidesHidden(slideIds, hidden): boolean[] {
      const { selected } = selectedSlides(slideIds);
      return slideGroup(() => selected.map((id) => handle.setSlideHidden(id, hidden)));
    },
    setSlideBackground(slideId, background): SlideBackgroundReceipt {
      return jsonWasmCall(() => doc.setSlideBackgroundJson(JSON.stringify({ slideId, background })), true);
    },
    setSlidesBackground(slideIds, background): SlideBackgroundReceipt[] {
      const { selected } = selectedSlides(slideIds);
      return slideGroup(() => selected.map((id) => handle.setSlideBackground(id, background)));
    },
    addSection(beforeSlideId, name, firstName): SectionReceipt {
      return jsonWasmCall(() => doc.addSectionJson(JSON.stringify({ beforeSlideId, name,
        ...(firstName === undefined ? {} : { firstName }) })), true);
    },
    renameSection(sectionId, name): SectionReceipt {
      return jsonWasmCall(() => doc.renameSectionJson(JSON.stringify({ sectionId, name })), true);
    },
    removeSection(sectionId): SectionReceipt {
      return jsonWasmCall(() => doc.removeSectionJson(JSON.stringify({ sectionId })), true);
    },
    moveSection(sectionId, toIndex): SectionReceipt {
      return jsonWasmCall(() => doc.moveSectionJson(JSON.stringify({ sectionId, toIndex })), true);
    },
    setSlideSize(size, mode = 'scale'): SlideSizeReceipt {
      return jsonWasmCall(() => doc.setSlideSizeJson(JSON.stringify({ size, mode })), true);
    },
    materializeMasters(): boolean {
      return jsonWasmCall(() => doc.materializeMastersJson(), true);
    },
    slideMotion(slideId): SlideMotion {
      return jsonWasmCall(() => doc.slideMotionJson(JSON.stringify({ slideId })));
    },
    setSlideTransition(slideId, transition): boolean {
      return jsonWasmCall(() => doc.setSlideTransitionJson(JSON.stringify({ slideId, transition })), true);
    },
    setSlidesTransition(slideIds, transition): boolean[] {
      const { selected } = selectedSlides(slideIds);
      return slideGroup(() => selected.map((id) => handle.setSlideTransition(id, transition)));
    },
    addAnimation(slideId, animation): AnimationReceipt {
      return jsonWasmCall(() => doc.addAnimationJson(JSON.stringify({ slideId, animation })), true);
    },
    setAnimation(slideId, animationId, patch): boolean {
      return jsonWasmCall(() => doc.setAnimationJson(JSON.stringify({ slideId, animationId, patch })), true);
    },
    removeAnimation(slideId, animationId): boolean {
      return jsonWasmCall(() => doc.removeAnimationJson(JSON.stringify({ slideId, animationId })), true);
    },
    moveAnimation(slideId, animationId, toIndex): boolean {
      return jsonWasmCall(() => doc.moveAnimationJson(JSON.stringify({ slideId, animationId, toIndex })), true);
    },
    setMasterView(on): void {
      wasmCall(() => doc.setMasterView(on));
    },
    masterView(): boolean {
      return wasmCall(() => doc.masterView());
    },
    addComment(slideId, comment): CommentReceipt {
      return jsonWasmCall(
        () =>
          doc.addCommentJson(
            JSON.stringify({
              slideId,
              author: comment.author,
              initials: comment.initials ?? '',
              text: comment.text,
              created: comment.created,
              ...(comment.xEmu === undefined ? {} : { xEmu: comment.xEmu }),
              ...(comment.yEmu === undefined ? {} : { yEmu: comment.yEmu }),
              ...(comment.shapeId === undefined ? {} : { shapeId: comment.shapeId }),
            })
          ),
        true
      );
    },
    startCommentThread(slideId, comment): CommentReceipt {
      const fresh = !handle.comments().length && handle.commentFlavor() !== 'modern';
      if (!fresh) return handle.addComment(slideId, comment);
      return slideGroup(() => {
        handle.setCommentFlavor('modern');
        return handle.addComment(slideId, comment);
      });
    },
    setCommentText(commentId, text, editor): CommentReceipt {
      if (editor !== undefined) {
        const comment = handle.comments().find((entry) => entry.id === commentId);
        if (comment && (comment.author !== editor.name || comment.initials !== (editor.initials ?? ''))) {
          throw new Error('Only a comment\'s author edits its text');
        }
      }
      return jsonWasmCall(() => doc.setCommentTextJson(JSON.stringify({ commentId, text })), true);
    },
    replyToComment(commentId, reply): CommentReceipt {
      return jsonWasmCall(
        () =>
          doc.replyToCommentJson(
            JSON.stringify({
              commentId,
              author: reply.author,
              initials: reply.initials ?? '',
              text: reply.text,
              created: reply.created,
            })
          ),
        true
      );
    },
    setCommentPosition(commentId, position): CommentReceipt {
      if (!Number.isSafeInteger(position.xEmu) || !Number.isSafeInteger(position.yEmu)) {
        throw new Error('Comment coordinates must be safe integer EMU');
      }
      return jsonWasmCall(
        () => doc.setCommentPositionJson(JSON.stringify({ commentId, ...position })), true
      );
    },
    setCommentStatus(commentId, resolved): CommentReceipt {
      return jsonWasmCall(
        () => doc.setCommentStatusJson(JSON.stringify({ commentId, resolved })),
        true
      );
    },
    removeComment(commentId): CommentReceipt {
      return jsonWasmCall(() => doc.removeCommentJson(JSON.stringify({ commentId })), true);
    },
    setCommentFlavor(flavor): CommentFlavor {
      return jsonWasmCall(() => doc.setCommentFlavorJson(JSON.stringify({ flavor })), true);
    },
    comments(): CommentSnapshot[] {
      return jsonWasmCall(() => doc.commentsJson());
    },
    commentFlavor(): CommentFlavor {
      return jsonWasmCall(() => doc.commentFlavorJson());
    },
    addTextBox(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addTextBoxJson(JSON.stringify({ slideId, draft })), true);
    },
    addTextBoxProfiled(slideId, draft): Profiled<ShapeReceipt> {
      return jsonWasmCall(
        () => doc.addTextBoxProfiledJson(JSON.stringify({ slideId, draft })),
        true
      );
    },
    addShape(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addShapeJson(JSON.stringify({ slideId, draft })), true);
    },
    addPicture(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addPictureJson(JSON.stringify({ slideId, ...draft })), true);
    },
    setShapeFill(slideId, shapeId, color): ShapeFillReceipt {
      return jsonWasmCall(
        () => doc.setShapeFillJson(JSON.stringify({ slideId, shapeId, color })),
        true
      );
    },
    setShapeStroke(slideId, shapeId, stroke): ShapeStrokeReceipt {
      return jsonWasmCall(
        () => doc.setShapeStrokeJson(JSON.stringify({ slideId, shapeId, stroke })),
        true
      );
    },
    setShapeAdjust(slideId, shapeId, adjustments): ShapeAdjustReceipt {
      return jsonWasmCall(
        () => doc.setShapeAdjustJson(JSON.stringify({ slideId, shapeId, adjustments })),
        true
      );
    },
    removeShape(slideId, shapeId): ShapeReceipt {
      return jsonWasmCall(
        () => doc.removeShapeJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    setShapeTransforms(slideId, entries): ShapeTransformReceipt {
      return jsonWasmCall(() => doc.setShapeTransformsJson(JSON.stringify({ slideId, entries })), true);
    },
    arrangeShapes(slideId, shapeIds, mode, relative): ShapeTransformReceipt {
      return jsonWasmCall(
        () => doc.arrangeShapesJson(JSON.stringify({ slideId, shapeIds, mode, ...(relative ? { relative } : {}) })),
        true
      );
    },
    groupShapes(slideId, shapeIds): ShapeReceipt {
      return jsonWasmCall(() => doc.groupShapesJson(JSON.stringify({ slideId, shapeIds })), true);
    },
    ungroupShapes(slideId, shapeIds): ShapesReceipt {
      return jsonWasmCall(() => doc.ungroupShapesJson(JSON.stringify({ slideId, shapeIds })), true);
    },
    removeShapes(slideId, shapeIds): ShapesReceipt {
      return jsonWasmCall(() => doc.removeShapesJson(JSON.stringify({ slideId, shapeIds })), true);
    },
    duplicateShapes(slideId, shapeIds, dx, dy): ShapesReceipt {
      return jsonWasmCall(() => doc.duplicateShapesJson(JSON.stringify({ slideId, shapeIds, dx, dy })), true);
    },
    addLine(slideId, draft): ShapeReceipt {
      return jsonWasmCall(() => doc.addLineJson(JSON.stringify({ slideId, draft })), true);
    },
    bringShapeToFront(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.bringShapeToFrontJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    sendShapeToBack(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.sendShapeToBackJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    bringShapeForward(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.bringShapeForwardJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    sendShapeBackward(slideId, shapeId): ShapeZOrderReceipt {
      return jsonWasmCall(
        () => doc.sendShapeBackwardJson(JSON.stringify({ slideId, shapeId })),
        true
      );
    },
    moveShape(slideId, shapeId, x, y): TransformReceipt {
      return jsonWasmCall(
        () => doc.moveShapeJson(JSON.stringify({ slideId, shapeId, x, y })),
        true
      );
    },
    moveShapeProfiled(slideId, shapeId, x, y): Profiled<TransformReceipt> {
      return jsonWasmCall(
        () => doc.moveShapeProfiledJson(JSON.stringify({ slideId, shapeId, x, y })),
        true
      );
    },
    resizeShape(slideId, shapeId, width, height): TransformReceipt {
      return jsonWasmCall(
        () => doc.resizeShapeJson(JSON.stringify({ slideId, shapeId, width, height })),
        true
      );
    },
    setShapeRect(slideId, shapeId, rect): TransformReceipt {
      return jsonWasmCall(
        () => doc.setShapeRectJson(JSON.stringify({ slideId, shapeId, rect })),
        true
      );
    },
    canUndo(): boolean {
      return wasmCall(() => doc.canUndo());
    },
    canRedo(): boolean {
      return wasmCall(() => doc.canRedo());
    },
    undoCaptureMode(): UndoCaptureMode {
      return wasmCall(() => doc.undoCaptureMode()) as UndoCaptureMode;
    },
    setUndoCaptureMode(mode): void {
      wasmCall(() => doc.setUndoCaptureMode(mode));
    },
    addUndoBoundary(): void {
      wasmCall(() => doc.addUndoBoundary());
    },
    undo(): HistoryResult {
      return jsonWasmCall(() => doc.undoJson(), true);
    },
    undoProfiled(): Profiled<HistoryResult, HistoryProfile> {
      return jsonWasmCall(() => doc.undoProfiledJson(), true);
    },
    redo(): HistoryResult {
      return jsonWasmCall(() => doc.redoJson(), true);
    },
    encodeStateVector(): Uint8Array {
      return wasmCall(() => doc.encodeStateVector());
    },
    encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array {
      return wasmCall(() =>
        remoteStateVector === undefined
          ? doc.encodeStateAsUpdate()
          : doc.encodeDiff(remoteStateVector)
      );
    },
    encodeDiff(remoteStateVector): Uint8Array {
      return wasmCall(() => doc.encodeDiff(remoteStateVector));
    },
    applyUpdate(update): DeckSnapshot {
      return jsonWasmCall(() => doc.applyUpdateJson(update), true);
    },
    onUpdate(listener): () => void {
      assertAlive();
      if (typeof listener !== 'function') throw new TypeError('update listener must be a function');
      const id = nextListenerId++;
      listeners.set(id, listener);
      try {
        ensureUpdateObserver();
      } catch (error) {
        listeners.delete(id);
        throw error;
      }
      let subscribed = true;
      return () => {
        if (!subscribed) return;
        subscribed = false;
        listeners.delete(id);
        clearUnusedUpdateObserver();
      };
    },
    dispose(): void {
      if (disposed) return;
      disposed = true;
      faces.length = 0;
      listeners.clear();
      pendingUpdates.length = 0;
      let disposalError: unknown;
      if (observerInstalled) {
        try {
          doc.clearUpdateObservation();
        } catch (error) {
          disposalError = error;
        }
        observerInstalled = false;
      }
      try {
        releasePng(doc);
      } catch (error) {
        disposalError ??= error;
      }
      try {
        renderer.free();
      } catch (error) {
        disposalError ??= error;
      }
      try {
        doc.free();
      } catch (error) {
        disposalError ??= error;
      }
      if (disposalError !== undefined) throw toError(disposalError);
    },
  };
  presentationContexts.set(handle, { doc, renderer, wasmCall, jsonWasmCall, peer: Boolean(peer) });
  Object.defineProperty(handle, Symbol.for('@betteroffice/pptx/slide-layout-cache'), {
    value: {
      snapshot: (): { snapshot: DeckSnapshot; keys: Record<string, string> } =>
        jsonWasmCall(() => renderer.snapshotWithLayoutKeysJson(doc)),
      key: (index: number): string =>
        wasmCall(() => renderer.slideLayoutKey(doc, index)),
      activate: (slideId: string, key: string): boolean =>
        wasmCall(() => renderer.setActiveSlide(doc, slideId, key)),
      hitTest: (slideId: string, x: number, y: number): HitTestResult | null =>
        jsonWasmCall(() => renderer.hitTestSlideJson(doc, slideId, x, y)),
    },
  });
  if (peer) {
    let stage: 'deck' | 'registering' | 'fonts' | 'ready' | 'failed' = 'deck';
    let manifest = '';
    let hydration: string | undefined;
    let replaying = false;

    const failStage = (error: unknown): never => {
      stage = 'failed';
      faces.length = 0;
      try { handle.dispose(); } catch {}
      throw peerError(error);
    };
    const requireStage = (expected: 'deck' | 'registering' | 'fonts' | 'ready' | 'failed'): void => {
      if (disposed || stage !== expected) {
        throw new PresentationPeerError('stage', `Presentation peer requires ${expected} stage`);
      }
    };

    peerInternals.set(handle, {
      metadata() {
        requireStage('ready');
        return jsonWasmCall(() => (doc as SessionMetadataDocument).sessionMetadataJson());
      },
      displayListJson(slideIndex) {
        requireStage('ready');
        return wasmCall(() => renderer.layoutSlideJson(doc, slideIndex));
      },
      async registerFonts() {
        try {
          requireStage('deck');
          stage = 'registering';
          const entries = [];
          for (const face of faces) {
            const digest = await globalThis.crypto.subtle.digest('SHA-256', face.bytes);
            requireStage('registering');
            entries.push({
              family: face.family, bold: face.bold ?? false, italic: face.italic ?? false,
              fallback: face.fallback,
              fingerprint: Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join(''),
            });
          }
          manifest = JSON.stringify(entries);
          wasmCall(() => {
            for (const face of faces) keepFace(registerFont(renderer, face, face.fallback), face, face.fallback);
            if (peer.kind === 'peer') doc.registerPeerFontsJson(manifest);
          });
          faces.length = 0;
          stage = 'fonts';
        } catch (error) {
          return failStage(error);
        }
      },
      adopt() {
        try {
          requireStage('fonts');
          if (peer.kind !== 'peer') {
            throw new PresentationPeerError('stage', 'Only a peer can adopt identity');
          }
          wasmCall(() => doc.adoptPeerIdentity());
          stage = 'ready';
        } catch (error) {
          return failStage(error);
        }
      },
      hydration() {
        if (peer.kind !== 'baseline') {
          throw new PresentationPeerError('stage', 'Only the worker baseline can capture hydration');
        }
        if (hydration !== undefined) {
          requireStage('ready');
          return hydration;
        }
        try {
          requireStage('fonts');
          hydration = wasmCall(() => doc.peerHydrationJson(manifest));
          stage = 'ready';
          return hydration;
        } catch (error) {
          return failStage(error);
        }
      },
      replay(envelope, captured) {
        requireStage('ready');
        if (replaying || flushingUpdates) {
          throw new PresentationPeerError('stage', 'Presentation replay cannot reenter');
        }
        replaying = true;
        try {
          const ownedJson = requestJson(envelope);
          return wasmCall(() => {
            const reply = JSON.parse(doc.replayJson(ownedJson)) as PresentationReplayReply;
            freezeReplayValue(reply);
            captured?.(reply);
            return reply;
          }, true);
        } finally {
          replaying = false;
        }
      },
    });
    for (const method of [
      ...replayMethods, 'insertTextProfiled', 'deleteTextProfiled', 'insertSlideProfiled',
      'addTextBoxProfiled', 'moveShapeProfiled', 'undoProfiled', 'applyUpdate',
      'setUndoCaptureMode', 'registerFont', 'registerFallbackFont', 'historyStep', 'readCommandContent',
    ] as const) {
      Object.defineProperty(handle, method, {
        value: () => { throw new PresentationPeerError('stage', 'Retained presentations require ordered replay'); },
      });
    }
  }
  return handle;
}

function freezeReplayValue(value: unknown): void {
  if (value === null || typeof value !== 'object') return;
  for (const child of Object.values(value)) freezeReplayValue(child);
  Object.freeze(value);
}

function peerError(error: unknown): PresentationPeerError {
  const mapped = toError(error);
  return mapped instanceof PresentationPeerError
    ? mapped : new PresentationPeerError('engine', mapped.message);
}

/** JSON for a host request; `JSON.stringify` would turn NaN and infinities into `null`. */
function requestJson(request: unknown): string {
  return JSON.stringify(request, (_key, value: unknown) => {
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw new RangeError('host requests must not contain NaN or infinite numbers');
    }
    return value;
  });
}

function registerFont(renderer: PptxRenderer, face: PptxFontFace, fallback = false): number {
  try {
    const register = fallback ? renderer.registerFallbackFont : renderer.registerFont;
    return register.call(renderer, face.family, face.bold ?? false, face.italic ?? false, face.bytes);
  } catch (error) {
    throw toError(error);
  }
}

function requireInitialized(): void {
  if (!initialized) throw new Error('pptx wasm is not initialized; call initWasm() first');
}

function clientId(): number {
  const random = globalThis.crypto;
  if (!random || typeof random.getRandomValues !== 'function') {
    throw new Error('crypto.getRandomValues is required to generate a collaboration client ID');
  }
  const values = new Uint32Array(2);
  let value: number;
  do {
    random.getRandomValues(values);
    value = (values[0] & 0x1fffff) * 0x1_0000_0000 + values[1];
  } while (value === 0 || value >= OPEN_SYNC_CLIENT);
  return value;
}

function construct<T>(operation: () => T): T {
  try {
    return operation();
  } catch (error) {
    throw toError(error);
  }
}

function jsonCall<T>(operation: () => string): T {
  try {
    return JSON.parse(operation()) as T;
  } catch (error) {
    throw toError(error);
  }
}

function call<T>(operation: () => string): T {
  return jsonCall(operation);
}

function toError(error: unknown): Error {
  if (error instanceof PresentationPeerError) return error;
  if (error !== null && typeof error === 'object' && 'name' in error &&
      error.name === 'PresentationPeerError' && 'code' in error && typeof error.code === 'string' &&
      'message' in error && typeof error.message === 'string') {
    return new PresentationPeerError(error.code, error.message);
  }
  if (error instanceof Error) return error;
  if (typeof error === 'string') {
    try {
      const parsed = JSON.parse(error);
      if (parsed.code === 'proposalPictureMediaTooLarge' && typeof parsed.totalBytes === 'number') {
        return new ProposalPictureMediaTooLargeError(parsed.totalBytes, parsed.limitBytes);
      }
      if (parsed.code === 'staleProposal' && Array.isArray(parsed.targets)
          && parsed.targets.every((target: unknown) => typeof target === 'string')) {
        return new StaleProposalError(parsed.targets);
      }
    } catch {}
  }
  return Object.assign(new Error(typeof error === 'string' ? error : String(error)), { cause: error });
}
