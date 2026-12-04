import type { FontDecoderMethods } from '../../../../shared/office-session/fontDecoder';
import type { FontCdnConfiguration } from '../../../../shared/office-session/fontCdn';
import type { PipeCommandPayload, PipeOutputBatch } from '../../../../shared/collaboration-pipe/protocol';
import type { PptxPresenceCursor, PptxPresencePeer } from '../collaboration/types';
import type { SessionFailure } from '../../../../shared/office-session/types';
import type { PresentationHandle } from '../wasm/loader';
import type { PptxPngOptions, PptxPngTarget } from '../wasm/pngOptions';
import type { PptxEditRequest, PptxEditResult, PptxReadRequest, PptxReadResult, PptxStoryTarget } from '../edits';
import type { DeckSnapshot, HyperlinkTarget, MasterSummary, ParagraphAlignment, ParagraphPropertiesPatch, SectionSnapshot, ShapeRect, ShapeDraft, PresetShapeDraft, ShapeReceipt, SlideDisplayList, TextStyle, TextStyleSnapshot } from '../types';
import type {
  PresentationSessionOpenOptions, PresentationSlideLayoutSummary, PresentationSlideSummary, PresentationWireFrame,
} from './methods';
import type { SlicedFontRead } from './commandSlicedFonts';
import type { DefaultFontFace } from '../../../../shared/pptxDefaultFonts';

export type PresentationCommandAccessMethods = Pick<PresentationHandle,
  'snapshot' | 'story' | 'findText' | 'validateEdits' | 'exportStructured' | 'exportMarkdown' | 'searchText' | 'listProposals' | 'comments' | 'previewProposal' | 'layoutProposalSlide' | 'layoutProposalDiffSlide' | 'layoutProposalDiffSlideById' | 'proposalSlideStrip' | 'layoutSlide' | 'encodeStateVector' | 'encodeStateAsUpdate' | 'slideMotion' | 'findAllText' | 'commentFlavor' | 'chartData' | 'theme' | 'builtinThemes' | 'themeFromFile' | 'shapeMedia' | 'mediaFile'>;
export type PresentationCommandAccessMethod = keyof PresentationCommandAccessMethods;
export type PresentationCommandAccessResult = ReturnType<PresentationCommandAccessMethods[PresentationCommandAccessMethod]>;

export type PresentationCommandMutationMethods = Pick<PresentationHandle,
  'insertTableRow' | 'deleteTableRow' | 'insertTableColumn' | 'deleteTableColumn' | 'addTable' | 'setTableCellFill' |
  'setTableCellBorders' | 'mergeTableCells' | 'splitTableCell' | 'distributeTable' | 'setTableStyleOptions' |
  'setPictureCrop' | 'replacePicture' | 'resetPicture' | 'setShapeAltText' | 'setChartData' |
  'applyTheme' | 'applyBuiltinTheme' | 'setThemeColor' | 'setThemeFont' | 'addMedia' | 'setMediaOptions' |
  'setShapeFill' | 'setShapeStroke' | 'setShapeAdjust' | 'removeShape' | 'setShapeTransforms' | 'arrangeShapes' |
  'groupShapes' | 'ungroupShapes' | 'removeShapes' | 'duplicateShapes' | 'addLine' | 'bringShapeToFront' |
  'sendShapeToBack' | 'bringShapeForward' | 'sendShapeBackward' | 'insertSlide' | 'deleteSlide' | 'moveSlide' | 'duplicateSlide' | 'deleteSlides' | 'moveSlides' | 'duplicateSlides' | 'setSlideNotes' | 'addComment' | 'replyToComment' | 'setCommentStatus' | 'setCommentPosition' | 'removeComment' | 'setCommentFlavor' | 'propose' | 'acceptProposal' | 'rejectProposal' |
  'setSlidesLayout' | 'setSlideHidden' | 'setSlidesHidden' | 'setSlideBackground' | 'setSlidesBackground' | 'addSection' |
  'renameSection' | 'removeSection' | 'moveSection' | 'setSlideSize' | 'materializeMasters' |
  'setSlideTransition' | 'setSlidesTransition' | 'addAnimation' | 'setAnimation' | 'removeAnimation' | 'moveAnimation' |
  'startCommentThread' | 'setCommentText' | 'replaceAllText'>;
export const PRESENTATION_COMMAND_MUTATIONS = ['insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn',
  'addTable', 'setTableCellFill', 'setTableCellBorders', 'mergeTableCells', 'splitTableCell', 'distributeTable',
  'setTableStyleOptions', 'setPictureCrop', 'replacePicture', 'resetPicture', 'setShapeAltText', 'setChartData', 'applyTheme', 'applyBuiltinTheme', 'setThemeColor', 'setThemeFont', 'addMedia', 'setMediaOptions', 'setShapeFill', 'setShapeStroke', 'setShapeAdjust', 'removeShape',
  'setShapeTransforms', 'arrangeShapes', 'groupShapes', 'ungroupShapes', 'removeShapes', 'duplicateShapes', 'addLine',
  'bringShapeToFront', 'sendShapeToBack', 'bringShapeForward', 'sendShapeBackward', 'insertSlide', 'deleteSlide', 'moveSlide', 'duplicateSlide', 'deleteSlides', 'moveSlides', 'duplicateSlides', 'setSlideNotes', 'addComment', 'replyToComment', 'setCommentStatus', 'setCommentPosition', 'removeComment', 'setCommentFlavor', 'propose', 'acceptProposal', 'rejectProposal',
  'setSlidesLayout', 'setSlideHidden', 'setSlidesHidden', 'setSlideBackground', 'setSlidesBackground', 'addSection', 'renameSection',
  'removeSection', 'moveSection', 'setSlideSize', 'materializeMasters',
  'setSlideTransition', 'setSlidesTransition', 'addAnimation', 'setAnimation', 'removeAnimation', 'moveAnimation',
  'startCommentThread', 'setCommentText', 'replaceAllText'] as const satisfies readonly (keyof PresentationCommandMutationMethods)[];

export type PresentationCommandMutation = { [K in keyof PresentationCommandMutationMethods]: {
  method: K; args: Parameters<PresentationCommandMutationMethods[K]>;
} }[keyof PresentationCommandMutationMethods];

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
  units: { x: number; y: number };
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

export type PresentationCommandSelectionReference =
  | { source: 'confirmed'; selection: PresentationCommandSelection }
  | { source: 'afterSeq'; seq: number };

export type PresentationCommandMotion = 'left' | 'right' | 'wordLeft' | 'wordRight'
  | 'lineStart' | 'lineEnd' | 'storyStart' | 'storyEnd' | 'up' | 'down' | 'nextCell' | 'previousCell';

export type PresentationCommandResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export type PresentationCommandFrameTag = Pick<PresentationCommandFrame,
  'slideId' | 'slideRevision' | 'coversThroughSeq' | 'documentEpoch' | 'incarnation'>;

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
  setChangeObserver: PresentationCommandInput & { enabled: boolean };
  invoke: PresentationCommandInput & PresentationCommandMutation;
  /** An array applies every update in order as one command. */
  applyRemoteUpdate: PresentationCommandInput & { bytes: ArrayBuffer | readonly ArrayBuffer[] };
  collabPipe: PresentationCommandInput & PipeCommandPayload<PptxPresenceCursor>;
  applyEdits: PresentationCommandInput & { request: PptxEditRequest };
  registerFont: PresentationCommandInput & { font: { family: string; bytes: ArrayBuffer; bold?: boolean; italic?: boolean }; fallback?: boolean };
  insertSlide: PresentationCommandInput & {
    index: number;
    layoutPartPath?: string;
  };
  /** With `paragraphs`, the new box holds formatted text, as a paste into it would leave it. */
  insertTextBox: PresentationCommandInput & { slideId: string; draft: ShapeDraft; paragraphs?: PresentationRichParagraph[] };
  insertShape: PresentationCommandInput & { slideId: string; draft: PresetShapeDraft };
  insertPicture: PresentationCommandInput & {
    slideId: string; name: string; rect: ShapeRect; contentType: string; bytes: ArrayBuffer;
  };
  /**
   * `toggle` adds the shape to the selection or takes it out, `add` adds it. A point inside the selected
   * group with `enter` selects the group's shape under it. `shapeIds` selects those shapes, the first
   * leading, `all` every shape of the slide, and `marquee` the top-level shapes it encloses, in canvas pixels.
   */
  selectObject: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
    mode?: 'replace' | 'toggle' | 'add';
  } & ({ x: number; y: number; scale: number; enter?: boolean } | { shapeId: string } | { shapeIds: string[] }
    | { all: true } | { marquee: ShapeRect });
  moveShape: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
  } & ({ target: PresentationCommandObjectTarget; x: number; y: number }
    | { at: PresentationCommandSelectionReference; shapeId: string; delta: { x: number; y: number } });
  setShapeRect: PresentationCommandInput & {
    frame: PresentationCommandFrameTag;
  } & ({ target: PresentationCommandObjectTarget; rect: ShapeRect }
    | { at: PresentationCommandSelectionReference; shapeId: string; handle: PresentationCommandResizeHandle;
      delta: { x: number; y: number } });
  undo: PresentationCommandInput;
  redo: PresentationCommandInput;
  activateSlide: Partial<PresentationCommandInput> & { slideId: string };
  insertText: PresentationCommandTextInput & { text: string; style?: TextStyle };
  /** With `paragraphs`, a formatted paste whose runs' text, joined by `\n` between paragraphs, is `text`. */
  replaceText: PresentationCommandTextInput & { text: string; style?: TextStyle; paragraphs?: PresentationRichParagraph[] };
  formatText: PresentationCommandTextInput & { patch: TextStyle; toggle?: 'bold' | 'italic' | 'underline' | 'strikethrough';
    fontSizeStep?: { direction: 'increase' | 'decrease'; sizes: readonly number[] } };
  setParagraphAlignment: PresentationCommandTextInput & { alignment: ParagraphAlignment | null };
  setParagraphProperties: PresentationCommandTextInput & { properties: ParagraphPropertiesPatch };
  /** At a caret inside a link, edits that link's whole extent. */
  setTextLink: PresentationCommandTextInput & { link: HyperlinkTarget | null };
  deleteBackward: PresentationCommandTextInput & { unit: 'codePoint'; count?: number };
  deleteForward: PresentationCommandTextInput & { unit: 'codePoint'; count?: number };
  paragraphBreak: PresentationCommandTextInput;
  moveSelection: PresentationCommandTextInput & { motion: PresentationCommandMotion; extend: boolean };
  selectAtPoint: PresentationCommandInput & {
    at?: PresentationCommandSelectionReference;
    frame: PresentationCommandFrameTag; x: number; y: number; extend: boolean;
    granularity?: 'character' | 'word' | 'paragraph'; drag?: boolean;
  };
  setSelection: PresentationCommandInput & {
    selection: PresentationCommandSelection | null; at?: PresentationCommandSelectionReference;
  };
  /**
   * Selects the cells of a table from `anchor` to `focus`, grown to whole merges, for the cell
   * commands; the caret goes to the anchor cell. Selecting text or a shape ends it.
   */
  selectTableCells: PresentationCommandInput & {
    slideId: string; shapeId: string; anchor: PresentationCommandTableCell; focus: PresentationCommandTableCell;
  };
  compositionStart: PresentationCommandTextInput & { compositionId: string };
  compositionEnd: PresentationCommandInput & {
    compositionId: string; cancelled?: boolean; at?: PresentationCommandSelectionReference;
  };
  compositionCommit: PresentationCommandTextInput & { compositionId: string; text: string; style?: TextStyle };
  setReadOnly: PresentationCommandInput & { readOnly: boolean };
  /**
   * Shows the masters and layouts in place of the slides, so their shapes take the slides' edits,
   * or the slides again. Entering puts the masters into the live model when the editor writes.
   */
  setMasterView: PresentationCommandInput & { enabled: boolean };
};

export type PresentationCommandKind = keyof PresentationCommandPayloads;

export type PresentationCommandAdmission = 'view' | 'read' | 'local-write' | 'remote-update' | 'mode';

export const PRESENTATION_COMMAND_ADMISSION = Object.freeze({
  setChangeObserver: 'mode', invoke: 'local-write',
  applyRemoteUpdate: 'remote-update', collabPipe: 'remote-update',
  applyEdits: 'local-write', registerFont: 'local-write',
  insertSlide: 'local-write', insertTextBox: 'local-write', insertShape: 'local-write', insertPicture: 'local-write',
  moveShape: 'local-write', setShapeRect: 'local-write', undo: 'local-write', redo: 'local-write',
  insertText: 'local-write', replaceText: 'local-write', formatText: 'local-write',
  setParagraphAlignment: 'local-write', setParagraphProperties: 'local-write', setTextLink: 'local-write',
  deleteBackward: 'local-write', deleteForward: 'local-write',
  paragraphBreak: 'local-write', compositionStart: 'local-write', compositionCommit: 'local-write',
  activateSlide: 'view', selectObject: 'view', moveSelection: 'view', selectAtPoint: 'view',
  setSelection: 'view', selectTableCells: 'view', compositionEnd: 'view', setReadOnly: 'mode', setMasterView: 'view',
} as const satisfies Record<PresentationCommandKind, PresentationCommandAdmission>);

export type PresentationCommandIntent = {
  [K in PresentationCommandKind]: { kind: K; payload: PresentationCommandPayloads[K] }
}[PresentationCommandKind];

export type PresentationCommandEnvelope = PresentationCommandIdentity & {
  seq: number;
  basis: PresentationCommandBasis;
  afterSeq?: number;
} & PresentationCommandIntent;

export type PresentationCommandRefusalReason =
  | 'bad-target'
  | 'invalid-offset'
  | 'stale-basis'
  | 'read-only'
  | 'dependency-refused'
  | 'invalid-composition'
  | 'invalid-payload'
  | 'unsupported'
  | 'unknown-outcome';

export class CommandOutcomeUnknown extends Error {
  readonly refusal: { seq: number; reason: 'unknown-outcome' };

  constructor(readonly seq: number, message: string) {
    super(message);
    this.name = 'CommandOutcomeUnknown';
    this.refusal = { seq, reason: 'unknown-outcome' };
  }
}

/** Opening needed more than an engine budget allows (today: more than 256 distinct font faces). */
export class PptxResourceLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PptxResourceLimitError';
  }
}

export type PresentationCommandFailure = CommandOutcomeUnknown | SessionFailure | PptxResourceLimitError;

export interface PresentationCommandOutcome {
  seq: number;
  status: 'applied' | 'noop' | 'refused' | 'cancelled';
  reason?: PresentationCommandRefusalReason;
  committed: boolean;
}

/** A list marker as a toolbar shows it. */
export type PresentationCommandListState =
  | { kind: 'none' }
  | { kind: 'bullet'; char: string; font: string | null }
  | { kind: 'number'; scheme: string; startAt: number };

/** The selected paragraphs' lists and spacing; a `null` field differs across them. */
export interface PresentationCommandParagraphState {
  list: PresentationCommandListState | null;
  /** The lowest and highest list level selected. */
  levels: { min: number; max: number };
  lineSpacing: { multiple: number } | { points: number } | null;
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
  hyperlink: { url: string } | null;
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
  range?: { firstRow: number; firstColumn: number; lastRow: number; lastColumn: number };
  /** Several cells are selected by `selectTableCells`. */
  cells?: boolean;
  /** The range's fill: `#RRGGBB`, `none` without one, `null` when the cells differ or use another fill. */
  fill?: string | null;
  /** The range is one merged cell, which splitting undoes. */
  merged?: boolean;
  /** The style flags of the table's `a:tblPr`. */
  style?: { firstRow: boolean; lastRow: boolean; firstCol: boolean; lastCol: boolean; bandRow: boolean; bandCol: boolean };
}

/** A selected picture's crop, the fraction of the image cut away at each edge. */
export interface PresentationCommandPictureState {
  crop: { left: number; top: number; right: number; bottom: number };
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
  notes?: { slideId: string; text: string } | null;
  proposals?: import('../proposals').Proposal[];
  object?: { formattable: boolean; geometry: string | null; fill: string | null; stroke: string | null;
    strokeWidth: number | null; adjustments: Record<string, number>; order: { index: number; count: number } | null;
    /** A single selected picture. */
    picture?: PresentationCommandPictureState | null;
    /** A single selected shape's alternative text. */
    altText?: PresentationCommandAltTextState | null;
    /** A single selected chart. */
    chart?: PresentationCommandChartState | null;
    /** A single selected media shape's file and playback. */
    media?: import('../types').MediaSnapshot | null;
    arrangement?: PresentationCommandArrangementState } | null;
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
  change?: PresentationCommandIdentity & { throughSeq: number; version: string; snapshot: DeckSnapshot };
  updates?: { bytes: ArrayBuffer; origin: 'local' | 'remote' }[];
  creation?: ShapeReceipt;
  editResult?: PptxEditResult;
  fontId?: number;
  activeSlideId?: string | null;
  historyThroughSeq?: number;
  slides?: PresentationSlideSummary[];
  size?: { width: number; height: number };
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

export interface PresentationCommandOpenOptions
  extends PresentationSessionOpenOptions, PresentationCommandIdentity {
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
  size: { width: number; height: number };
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
} & (
  | { status: 'unchanged' }
  | { status: 'refused'; reason: 'bad-target' }
  | { status: 'frame'; frame: PresentationCommandFrame }
);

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
  checkpointCommandEditor(fence: PresentationCommandFence, options?: { rebase?: boolean }): PresentationCommandSaveResult;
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
  checkpoint?(options?: { rebase?: boolean }): Promise<PresentationCommandSaveResult>;
  preparePicture?(bytes: ArrayBuffer): Promise<ArrayBuffer>;
  read(request?: PptxReadRequest): Promise<PresentationCommandReadResult>;
  previewShapeRect(
    frame: PresentationCommandFrameTag, target: PresentationCommandObjectTarget, rect: ShapeRect,
  ): Promise<SlideDisplayList>;
  thumbnail(slideId: string, knownRevision?: number): Promise<PresentationCommandThumbnailResult>;
  subscribe(listener: (ack: PresentationCommandAck) => void): () => void;
  subscribeFrame(listener: (frame: PresentationCommandFrame) => void): () => void;
  subscribeMedia(listener: (media: PresentationCommandFrame['media']) => void): () => void;
  subscribeUpdate?(listener: (update: Uint8Array, origin: 'local' | 'remote') => void): () => void;
  subscribeFailure(listener: (error: PresentationCommandFailure) => void): () => void;
  dispose(): Promise<void>;
}

export const PRESENTATION_COMMAND_METHODS = {
  decodeFontFace: true,
  prefetchCoverageFonts: true,
  readCoverageFont: true,
  wholeCoverageFonts: true,
  openCommandEditor: true,
  command: true,
  previewShapeRect: true,
  thumbnailFrame: true,
  flushCommandEditor: true,
  saveCommandEditor: true,
  renderCommandPng: true,
  readEditor: true,
  prepareCommandPicture: true,
  accessCommandEditor: true,
  checkpointCommandEditor: true,
} satisfies { readonly [K in keyof PresentationCommandMethods]-?: true };
