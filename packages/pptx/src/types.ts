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
export type HyperlinkTarget = { kind: 'url'; href: string } | { kind: 'slide'; slideId: string };

/** A link an edit set on a run; `none` removes the link the file gave it. */
export type TextRunLink = HyperlinkTarget | { kind: 'none' };

export interface TextRunSnapshot {
  text: string;
  style: TextStyleSnapshot;
  /** The run's edited link; absent keeps what the file declares. */
  link?: TextRunLink;
}

/** `a:lnSpc`, `a:spcBef` or `a:spcAft`: a percentage (1.5 is 150%) or points. */
export type ParagraphSpacing = { type: 'percent'; value: number } | { type: 'points'; value: number };

/** The typeface a list marker is drawn in. */
export type BulletFont = { type: 'followText' } | { type: 'typeface'; value: string };

/**
 * Paragraph properties a range sets on every paragraph it touches; absent fields stay as they
 * are. `bullet` and `numbering` both set the list marker, so give at most one; `null` removes it.
 */
export interface ParagraphPropertiesPatch {
  /** A one-character marker and its typeface; without one the marker follows the text's font. */
  bullet?: { char: string; font?: string } | null;
  /** An `a:buAutoNum` scheme, such as `arabicPeriod`, and the first number, 1 by default. */
  numbering?: { scheme: string; startAt?: number } | null;
  /** 0 to 8. */
  level?: number;
  /** Moves each paragraph this many levels, staying within 0 to 8. */
  levelDelta?: number;
  /** A multiple of single spacing, or exact points. */
  lineSpacing?: { multiple: number } | { points: number };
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
export type ColorTransform =
  | {
      kind:
        | 'tint' | 'shade'
        | 'hue' | 'hueMod' | 'hueOff'
        | 'sat' | 'satMod' | 'satOff'
        | 'lum' | 'lumMod' | 'lumOff'
        | 'red' | 'redMod' | 'redOff'
        | 'green' | 'greenMod' | 'greenOff'
        | 'blue' | 'blueMod' | 'blueOff'
        | 'alpha' | 'alphaMod' | 'alphaOff';
      value: number;
    }
  | { kind: 'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma' };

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
  stops: Array<{ position: number; color: ColorValue }>;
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

export type BlipEffect =
  | { type: 'biLevel'; threshold: number }
  | { type: 'grayscale' }
  | { type: 'luminance'; brightness: number; contrast: number }
  | { type: 'duotone'; shadow: ColorValue | null; highlight: ColorValue | null }
  | { type: 'colorChange'; from: ColorValue | null; to: ColorValue | null; useAlpha?: boolean };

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
  pendingMedia?: { contentType: string; base64: string } | null;
  blipEffects?: BlipEffect[];
  /** A picture's `a:srcRect` an edit set, in thousandths of a percent per edge; absent keeps the file's. */
  crop?: { left: number; top: number; right: number; bottom: number };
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
  backgroundPicture?: { mediaPartPath?: string };
  shapes: ShapeSnapshot[];
  /** How the slideshow brings the slide in and moves past it; absent without a transition. */
  transition?: SlideTransition;
  /** The effects of the slide's main sequence, in the order they play; absent without any. */
  animations?: AnimationSnapshot[];
}

/** Transition kinds the slideshow plays; any other kind plays as a cut. */
export type SlideTransitionKind =
  | 'none' | 'cut' | 'fade' | 'push' | 'wipe' | 'split' | 'reveal' | 'cover' | 'uncover' | 'zoom';

/**
 * The way a transition moves: `left`, `right`, `up`, `down` and the diagonals for push, wipe,
 * cover and uncover; `left` and `right` for reveal; `in` and `out` for zoom; and for split the
 * axis and the way it opens.
 */
export type SlideTransitionDirection =
  | 'left' | 'right' | 'up' | 'down' | 'leftUp' | 'rightUp' | 'leftDown' | 'rightDown' | 'in' | 'out'
  | 'horizontalIn' | 'horizontalOut' | 'verticalIn' | 'verticalOut';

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
export type AnimationDirection =
  | 'bottom' | 'left' | 'right' | 'top' | 'up' | 'down' | 'object' | 'slide' | 'clockwise' | 'counterClockwise'
  | 'both' | 'horizontal' | 'vertical';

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
export type SlideBackground =
  | { kind: 'fill'; fill: ShapeFill }
  | { kind: 'picture'; picture: PictureMedia }
  | { kind: 'inherit' };

export interface SlideBackgroundReceipt {
  slideId: string;
  before: ShapeFill | null;
  after: ShapeFill | null;
  /** The slide shows an image an edit set. */
  picture?: boolean;
}

/** A slide's own background as a toolbar shows it. */
export type SlideBackgroundSummary =
  | { kind: 'color'; color?: string }
  | { kind: 'gradient' }
  | { kind: 'picture' }
  | { kind: 'none' };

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
export type LineDash = 'solid' | 'dot' | 'dash' | 'lgDash' | 'dashDot' | 'lgDashDot' | 'lgDashDotDot'
  | 'sysDash' | 'sysDot' | 'sysDashDot' | 'sysDashDotDot';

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
  changes: { shapeId: string; before: ShapeGeometry; after: ShapeGeometry }[];
}

/** How shapes line up: an edge or center to align, or even gaps to distribute. */
export type ArrangeMode = 'alignLeft' | 'alignCenter' | 'alignRight' | 'alignTop' | 'alignMiddle' | 'alignBottom'
  | 'distributeHorizontally' | 'distributeVertically';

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
  start: { x: number; y: number };
  end: { x: number; y: number };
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

export type GeometryPathCommand =
  | { type: 'move'; x: number; y: number }
  | { type: 'line'; x: number; y: number }
  | { type: 'quad'; cpx: number; cpy: number; x: number; y: number }
  | {
      type: 'cubic';
      cp1x: number;
      cp1y: number;
      cp2x: number;
      cp2y: number;
      x: number;
      y: number;
    }
  | { type: 'close' };

export type Paint =
  | { kind: 'solid'; color: string }
  | {
      kind: 'gradient';
      gradientType: 'linear' | 'radial' | 'rectangular' | 'path';
      angleDeg?: number;
      stops: Array<{ position: number; color: string }>;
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
  paths?: Array<{ path: GeometryPathCommand[]; fill: boolean; stroke?: Stroke }>;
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
export type ImageEffect =
  | { kind: 'biLevel'; threshold: number }
  | { kind: 'grayscale' }
  | { kind: 'alpha'; amount: number }
  | { kind: 'luminance'; brightness: number; contrast: number }
  | { kind: 'duotone'; shadow: string; highlight: string }
  | { kind: 'colorChange'; from: string; to: string; useAlpha?: boolean };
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
  destination?: { x: number; y: number; w: number; h: number };
  /** `a:tile`: repeat the picture at its own size, scaled by these fractions. */
  tile?: { scaleX: number; scaleY: number };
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

export type TextLinkTarget =
  | { kind: 'url'; href: string }
  | { kind: 'slide'; index: number }
  | { kind: 'jump'; jump: 'next' | 'previous' | 'first' | 'last' }
  | { kind: 'slideId'; slideId: string };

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

export type SlidePrimitive =
  | ShapePrimitive
  | ImagePrimitive
  | TextBoxPrimitive
  | PlaceholderPrimitive
  | ChartPrimitive
  | TablePrimitive;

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

export type HitTestResult =
  | { kind: 'shape'; shapeId: string }
  | { kind: 'text'; shapeId: string; storyId: string; position: number };

export interface UpdateEvent {
  origin: 'local' | 'remote';
  update: Uint8Array;
}

export interface TextParagraphDraft {
  bullet?: boolean;
  alignment?: ParagraphAlignment | 'justLow' | 'dist' | 'thaiDist' | null;
  runs: Array<{ text: string; style?: TextStyle }>;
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
export type ThemeColorSlot = 'dk1' | 'lt1' | 'dk2' | 'lt2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' |
  'accent5' | 'accent6' | 'hlink' | 'folHlink';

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
  fonts: { major: string; minor: string };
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
export type TableBorderEdges = 'all' | 'outside' | 'inside' | 'none' | 'top' | 'bottom' | 'left' | 'right'
  | 'insideHorizontal' | 'insideVertical';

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
